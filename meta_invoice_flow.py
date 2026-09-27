"""Meta WhatsApp Cloud API and encrypted BillZet invoice Flow endpoint."""

import base64
import hashlib
import hmac
import json
import math
import os
import re
import secrets
from contextlib import closing
from datetime import datetime, timedelta
from threading import Thread

import requests
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from flask import Response, jsonify, request


def _config():
    return {
        "app_secret": os.getenv("BILLZET_META_APP_SECRET", ""),
        "verify_token": os.getenv("BILLZET_META_VERIFY_TOKEN", ""),
        "access_token": os.getenv("BILLZET_META_ACCESS_TOKEN", ""),
        "phone_id": os.getenv("BILLZET_META_PHONE_NUMBER_ID", ""),
        "flow_id": os.getenv("BILLZET_META_FLOW_ID", ""),
        "private_key": os.getenv("BILLZET_META_FLOW_PRIVATE_KEY", "").replace("\\n", "\n"),
        "key_password": os.getenv("BILLZET_META_FLOW_KEY_PASSWORD", ""),
        "graph_version": os.getenv("BILLZET_META_GRAPH_VERSION", "v25.0"),
        "flow_mode": os.getenv("BILLZET_META_FLOW_MODE", "draft"),
    }


def _digits(value):
    return re.sub(r"\D", "", str(value or ""))


def _sender_for(wa_id):
    return "whatsapp:+" + _digits(wa_id)


def _find_vendor(core, wa_id):
    sender = _sender_for(wa_id)
    vendor = core.get_vendor(sender)
    if vendor:
        return vendor
    number = _digits(wa_id)
    if len(number) < 10:
        return None
    with closing(core.db_connect()) as conn:
        matches = []
        for candidate in conn.execute("SELECT * FROM vendors"):
            stored = _digits(candidate[5])
            if stored == number or (len(stored) == 10 and number == "91" + stored):
                matches.append(candidate)
    return matches[0] if len(matches) == 1 else None


def _api_message(config, to, message):
    response = requests.post(
        f"https://graph.facebook.com/{config['graph_version']}/{config['phone_id']}/messages",
        headers={"Authorization": f"Bearer {config['access_token']}"},
        json={"messaging_product": "whatsapp", "to": _digits(to), "recipient_type": "individual", **message},
        timeout=8,
    )
    response.raise_for_status()


def _send_text(config, to, body):
    _api_message(config, to, {"type": "text", "text": {"body": body}})


def _send_flow(config, to, token, buyer_options):
    params = {
        "flow_message_version": "3",
        "flow_action": "navigate",
        "flow_token": token,
        "flow_id": config["flow_id"],
        "flow_cta": "Create invoice",
        "flow_action_payload": {"screen": "BUYER", "data": {"error": "", "buyer_options": buyer_options}},
    }
    if config["flow_mode"] == "draft":
        params["mode"] = "draft"
    _api_message(config, to, {
        "type": "interactive",
        "interactive": {
            "type": "flow",
            "header": {"type": "text", "text": "BillZet invoice"},
            "body": {"text": "Add buyer details and invoice items."},
            "action": {"name": "flow", "parameters": params},
        },
    })


def _deliver_invoice(config, to, result, logger):
    try:
        _send_text(config, to, result)
        match = re.search(r"https://\S+/bill/[A-Za-z0-9_-]+", result)
        if match:
            _api_message(config, to, {"type": "document", "document": {
                "link": match.group(0), "filename": "BillZet-Invoice.pdf",
                "caption": "Your BillZet invoice",
            }})
    except requests.RequestException:
        logger.exception("Invoice created but WhatsApp delivery failed")


def _init_db(core):
    with closing(core.db_connect()) as conn, conn:
        conn.execute("""CREATE TABLE IF NOT EXISTS meta_invoice_flows (
            token TEXT PRIMARY KEY, sender TEXT NOT NULL, vendor_id INTEGER NOT NULL,
            buyer_name TEXT NOT NULL DEFAULT '', invoice_date TEXT NOT NULL DEFAULT '',
            buyer_json TEXT NOT NULL DEFAULT '{}', options_json TEXT NOT NULL DEFAULT '{}',
            items_json TEXT NOT NULL DEFAULT '[]',
            status TEXT NOT NULL DEFAULT 'open', result TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        )""")
        columns = {row[1] for row in conn.execute("PRAGMA table_info(meta_invoice_flows)")}
        if "options_json" not in columns:
            conn.execute("ALTER TABLE meta_invoice_flows ADD COLUMN options_json TEXT NOT NULL DEFAULT '{}'")
        conn.execute("""CREATE TABLE IF NOT EXISTS meta_webhook_events (
            message_id TEXT PRIMARY KEY, created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        )""")


def _claim_event(core, message_id):
    if not message_id:
        return False
    with closing(core.db_connect()) as conn, conn:
        return bool(conn.execute("INSERT OR IGNORE INTO meta_webhook_events(message_id) VALUES(?)", (message_id,)).rowcount)


def _new_session(core, wa_id, vendor):
    token = secrets.token_urlsafe(32)
    with closing(core.db_connect()) as conn, conn:
        conn.execute("INSERT INTO meta_invoice_flows(token,sender,vendor_id) VALUES(?,?,?)",
                     (token, _digits(wa_id), vendor[0]))
    return token


def _session(core, token):
    with closing(core.db_connect()) as conn:
        row = conn.execute("SELECT token,sender,vendor_id,buyer_name,invoice_date,buyer_json,options_json,items_json,status,result,created_at FROM meta_invoice_flows WHERE token=?", (token,)).fetchone()
    if not row:
        return None
    keys = ("token", "sender", "vendor_id", "buyer_name", "invoice_date", "buyer_json", "options_json", "items_json", "status", "result", "created_at")
    record = dict(zip(keys, row))
    try:
        created = datetime.fromisoformat(record["created_at"])
    except ValueError:
        return None
    if created < datetime.now() - timedelta(hours=24):
        return None
    return record


def _update(core, token, **fields):
    allowed = {"buyer_name", "invoice_date", "buyer_json", "options_json", "items_json", "status", "result"}
    if not fields or not set(fields) <= allowed:
        raise ValueError("Invalid Flow update")
    assignments = ", ".join(f"{key}=?" for key in fields)
    with closing(core.db_connect()) as conn, conn:
        conn.execute(f"UPDATE meta_invoice_flows SET {assignments} WHERE token=?", (*fields.values(), token))


def _buyer_options(core, vendor_id):
    with closing(core.db_connect()) as conn:
        rows = conn.execute("SELECT id,name FROM buyers WHERE vendor_id=? ORDER BY name LIMIT 199", (vendor_id,)).fetchall()
    return [{"id": "manual", "title": "New or other buyer"}] + [
        {"id": str(row[0]), "title": row[1][:30]} for row in rows
    ]


def _product_options(core, vendor_id):
    products = core.get_products_for_vendor(vendor_id)[:199]
    return [{"id": "manual", "title": "New or other item"}] + [
        {"id": str(row[0]), "title": row[2][:30]} for row in products
    ]


def _state_options(core, include_auto=False):
    choices = [{"id": code, "title": name[:30]} for code, name in core.STATE_CODES.items()]
    return ([{"id": "AUTO", "title": "Use buyer state"}] if include_auto else []) + choices


def _buyer_screen(core, vendor_id, error=""):
    return {"screen": "BUYER", "data": {"error": error, "buyer_options": _buyer_options(core, vendor_id)}}


def _details_screen(core, error=""):
    return {"screen": "BUYER_DETAILS", "data": {"error": error, "states": _state_options(core)}}


def _invoice_screen(core, error=""):
    return {"screen": "INVOICE", "data": {"error": error, "states": _state_options(core, include_auto=True)}}


def _item_screen(core, vendor_id, items, error=""):
    count = len(items) + 1
    return {"screen": "ITEM", "data": {
        "item_count": str(count),
        "summary": f"Item {count}. {len(items)} saved so far.",
        "error": error,
        "product_options": _product_options(core, vendor_id),
    }}


def _flow_error(core, vendor_id, screen, message, items=None):
    if screen == "ITEM":
        return _item_screen(core, vendor_id, items or [], message)
    if screen == "BUYER":
        return _buyer_screen(core, vendor_id, message)
    if screen == "BUYER_DETAILS":
        return _details_screen(core, message)
    if screen == "INVOICE":
        return _invoice_screen(core, message)
    return {"screen": screen, "data": {"error": message}}


def _number(value, label, allow_zero=False):
    try:
        result = float(str(value).strip())
    except (TypeError, ValueError):
        raise ValueError(f"Enter a valid {label}.") from None
    if not math.isfinite(result) or (result < 0 if allow_zero else result <= 0):
        raise ValueError(f"Enter a valid {label}.")
    return result


def _parse_item(core, data, vendor_id):
    product_id = str(data.get("product_choice") or "manual")
    selected = None
    if product_id != "manual":
        with closing(core.db_connect()) as conn:
            selected = conn.execute("SELECT * FROM vendor_products WHERE id=? AND vendor_id=? AND is_active=1",
                                    (product_id, vendor_id)).fetchone()
        if not selected:
            raise ValueError("Choose a saved product or enter a new item.")
    name = selected[2] if selected else str(data.get("item_name") or "").strip()
    if not 1 <= len(name) <= 120:
        raise ValueError("Enter an item name.")
    qty = _number(data.get("qty"), "quantity")
    rate = _number(data.get("rate"), "rate", allow_zero=True)
    discount = _number(data.get("discount") or 0, "discount", allow_zero=True)
    if discount > qty * rate:
        raise ValueError("Discount cannot exceed item value.")
    product = selected or core.find_product_for_vendor(vendor_id, name)
    hsn = (product[5] if selected else core.clean_hsn_code(str(data.get("hsn_code") or "")) or
           (product[5] if product else ""))
    if not hsn or not core.hsn_exists(hsn):
        raise ValueError("Enter an HSN code available in BillZet.")
    unit_choice = str(data.get("unit_choice") or "AUTO").upper()
    if unit_choice == "OTHER":
        unit = str(data.get("unit_other") or "").strip().upper()
    elif unit_choice == "AUTO":
        unit = str(data.get("unit") or (product[4] if product else "NOS")).strip().upper()
    else:
        unit = unit_choice
    if not re.fullmatch(r"[A-Z]{1,10}", unit):
        raise ValueError("Enter a valid unit, for example NOS or KG.")
    return {"item": name, "hsn_code": hsn, "qty": qty, "rate": rate, "discount": discount, "unit": unit}


def _handle_flow(core, config, body):
    action = body.get("action")
    if action == "ping":
        return {"data": {"status": "active"}}
    if body.get("data", {}).get("error"):
        return {"data": {"acknowledged": True}}
    token = body.get("flow_token")
    state = _session(core, token)
    if not state:
        return {"screen": "BUYER", "data": {
            "error": "This invoice session expired. Send Bill again.",
            "buyer_options": [{"id": "manual", "title": "New or other buyer"}],
        }}
    if state["status"] == "complete":
        return {"screen": "SUCCESS", "data": {"summary": state["result"], "extension_message_response": {"params": {"flow_token": token}}}}
    if state["status"] != "open":
        return _flow_error(core, state["vendor_id"], "ITEM", "This invoice is being processed. Please wait.")
    if action == "INIT":
        return _buyer_screen(core, state["vendor_id"])
    if action == "BACK":
        screen = body.get("screen") or "BUYER"
        if screen == "ITEM":
            return _item_screen(core, state["vendor_id"], json.loads(state["items_json"]))
        return _flow_error(core, state["vendor_id"], screen, "")
    if action != "data_exchange":
        raise ValueError("Unsupported Flow action")
    screen = body.get("screen")
    data = body.get("data") or {}
    if screen == "BUYER":
        choice = str(data.get("buyer_choice") or "manual")
        buyer_name = str(data.get("buyer_name") or "").strip().title()
        if choice != "manual":
            with closing(core.db_connect()) as conn:
                row = conn.execute("SELECT name FROM buyers WHERE id=? AND vendor_id=?", (choice, state["vendor_id"])).fetchone()
            if not row:
                return _buyer_screen(core, state["vendor_id"], "Choose a saved buyer or enter a name.")
            buyer_name = row[0]
        if not 2 <= len(buyer_name) <= 100:
            return _buyer_screen(core, state["vendor_id"], "Enter a buyer name.")
        vendor = core.get_vendor_by_id(state["vendor_id"])
        if not vendor:
            return _buyer_screen(core, state["vendor_id"], "Vendor account not found.")
        buyer = core.get_buyer(buyer_name, vendor_id=vendor[0])
        _update(core, token, buyer_name=buyer_name)
        if buyer and not core.buyer_missing_fields(core.buyer_record_to_data(buyer)):
            return _invoice_screen(core)
        return _details_screen(core)
    if screen == "BUYER_DETAILS":
        gstin = core.clean_gstin(str(data.get("gstin") or ""))
        phone = core.clean_phone(str(data.get("phone") or ""))
        address = str(data.get("billing_address") or "").strip()
        if not gstin or not phone or len(address) < 5:
            return _details_screen(core, "Enter GSTIN (or NILL), address and a 10-digit phone.")
        if gstin == "UNREGISTERED":
            state_code = core.clean_state_code(str(data.get("state_code") or ""))
            if not state_code:
                return _details_screen(core, "Choose the buyer's state for a non-GST buyer.")
        else:
            state_code = core.clean_state_code(gstin[:2])
            if not state_code:
                return _details_screen(core, "The GSTIN has an unknown state code.")
        _update(core, token, buyer_json=json.dumps({
            "gstin": gstin, "phone": phone, "billing_address": address,
            "state_code": state_code, "state": core.buyer_state_name_from_code(state_code),
        }))
        return _invoice_screen(core)
    if screen == "INVOICE":
        try:
            invoice_no = core.validate_custom_invoice_no(data.get("invoice_no"))
        except ValueError as exc:
            return _invoice_screen(core, str(exc))
        raw_date = str(data.get("invoice_date") or "today").strip()
        if raw_date.lower() in ("today", "aaj"):
            invoice_date = core.parse_flexible_date("today")
        else:
            for date_format in ("%Y-%m-%d", "%d.%m.%y"):
                try:
                    invoice_date = datetime.strptime(raw_date, date_format).strftime("%d.%m.%y")
                    break
                except ValueError:
                    pass
            else:
                return _invoice_screen(core, "Choose a valid invoice date, or leave it blank for today.")
        shipping_address = str(data.get("shipping_address") or "").strip()
        if shipping_address and len(shipping_address) < 5:
            return _invoice_screen(core, "Enter a complete shipping address or leave it blank.")
        pos_choice = str(data.get("place_of_supply_code") or "AUTO")
        pos_code = "" if pos_choice == "AUTO" else core.clean_state_code(pos_choice)
        if pos_choice != "AUTO" and not pos_code:
            return _invoice_screen(core, "Choose a valid place of supply state.")
        buyer = core.get_buyer(state["buyer_name"], vendor_id=state["vendor_id"])
        if buyer and buyer[2] == "UNREGISTERED" and not buyer[8] and not pos_code:
            return _invoice_screen(core, "Choose a place of supply for this buyer.")
        reverse_charge = str(data.get("reverse_charge") or "No")
        if reverse_charge not in ("Yes", "No"):
            return _invoice_screen(core, "Choose Yes or No for reverse charge.")
        _update(core, token, invoice_date=invoice_date, options_json=json.dumps({
            "invoice_no": invoice_no,
            "shipping_address": shipping_address, "place_of_supply_code": pos_code,
            "reverse_charge": reverse_charge,
        }))
        return _item_screen(core, state["vendor_id"], json.loads(state["items_json"]))
    if screen == "ITEM":
        items = json.loads(state["items_json"])
        try:
            expected = int(data.get("item_count"))
        except (TypeError, ValueError):
            return _flow_error(core, state["vendor_id"], screen, "Please refresh this invoice form.", items)
        if expected <= len(items):
            return _item_screen(core, state["vendor_id"], items)
        if expected != len(items) + 1:
            return _flow_error(core, state["vendor_id"], screen, "Please refresh this invoice form.", items)
        try:
            item = _parse_item(core, data, state["vendor_id"])
        except ValueError as exc:
            return _flow_error(core, state["vendor_id"], screen, str(exc), items)
        items.append(item)
        choice = data.get("next_step")
        if choice not in ("add", "finish"):
            return _flow_error(core, state["vendor_id"], screen, "Choose Add another or Finish invoice.", items[:-1])
        _update(core, token, items_json=json.dumps(items))
        if choice == "add":
            return _item_screen(core, state["vendor_id"], items)
        return _finish(core, config, token, state, items)
    raise ValueError("Unknown Flow screen")


def _finish(core, config, token, state, items):
    with closing(core.db_connect()) as conn, conn:
        changed = conn.execute("UPDATE meta_invoice_flows SET status='processing' WHERE token=? AND status='open'", (token,)).rowcount
    if not changed:
        return _flow_error(core, state["vendor_id"], "ITEM", "This invoice is already being processed.", items)
    try:
        vendor = core.get_vendor_by_id(state["vendor_id"])
        if not vendor:
            raise ValueError("Vendor account not found")
        buyer = core.get_buyer(state["buyer_name"], vendor_id=vendor[0])
        if not buyer or core.buyer_missing_fields(core.buyer_record_to_data(buyer)):
            details = json.loads(state["buyer_json"])
            if not details:
                raise ValueError("Buyer details are missing")
            core.save_buyer(state["buyer_name"], details["gstin"], vendor_id=vendor[0],
                            phone=details["phone"], billing_address=details["billing_address"],
                            shipping_address=details["billing_address"],
                            state=details["state"], state_code=details["state_code"])
            buyer = core.get_buyer(state["buyer_name"], vendor_id=vendor[0])
        options = json.loads(state["options_json"])
        parsed = {"buyer_name": state["buyer_name"], "date": state["invoice_date"], "items": items,
                  "item": items[0]["item"], "hsn_code": items[0]["hsn_code"],
                  "qty": items[0]["qty"], "rate": items[0]["rate"], **options}
        result = core._build_bill(parsed, buyer[2], _sender_for(state["sender"]), vendor)
        _update(core, token, status="complete", result=result)
        Thread(target=_deliver_invoice, args=(config, state["sender"], result, core.app.logger), daemon=True).start()
        return {"screen": "SUCCESS", "data": {"summary": "Invoice created. Check the chat for the PDF link.",
                                               "extension_message_response": {"params": {"flow_token": token}}}}
    except ValueError as exc:
        _update(core, token, status="failed")
        return _flow_error(core, state["vendor_id"], "ITEM", str(exc), items)
    except Exception:
        _update(core, token, status="failed")
        core.app.logger.exception("Meta invoice Flow failed")
        return _flow_error(core, state["vendor_id"], "ITEM", "Invoice could not be completed. Please contact BillZet support.", items)


def _decrypt(config, body):
    encrypted_key = base64.b64decode(body["encrypted_aes_key"], validate=True)
    encrypted_data = base64.b64decode(body["encrypted_flow_data"], validate=True)
    iv = base64.b64decode(body["initial_vector"], validate=True)
    if len(iv) != 16:
        raise ValueError("Invalid Flow IV")
    password = config["key_password"].encode() if config["key_password"] else None
    private_key = serialization.load_pem_private_key(config["private_key"].encode(), password=password)
    aes_key = private_key.decrypt(encrypted_key, padding.OAEP(mgf=padding.MGF1(algorithm=hashes.SHA256()), algorithm=hashes.SHA256(), label=None))
    decrypted = AESGCM(aes_key).decrypt(iv, encrypted_data, None)
    return json.loads(decrypted), aes_key, iv


def _encrypt(reply, aes_key, iv):
    response_iv = bytes(byte ^ 0xFF for byte in iv)
    data = json.dumps(reply, separators=(",", ":")).encode()
    return base64.b64encode(AESGCM(aes_key).encrypt(response_iv, data, None)).decode()


def _valid_signature(secret):
    if not secret:
        return False
    expected = "sha256=" + hmac.new(secret.encode(), request.get_data(), hashlib.sha256).hexdigest()
    return hmac.compare_digest(expected, request.headers.get("X-Hub-Signature-256", ""))


def _register_public_key_if_requested(config, logger):
    if os.getenv("BILLZET_META_REGISTER_PUBLIC_KEY") != "1":
        return False
    if (not config.get("access_token") or not config.get("private_key") or
            not re.fullmatch(r"\d+", config.get("phone_id", "")) or
            not re.fullmatch(r"v\d+\.\d+", config.get("graph_version", ""))):
        logger.error("Meta public key registration skipped: configuration is incomplete")
        return False
    try:
        password = config.get("key_password", "").encode() or None
        private_key = serialization.load_pem_private_key(config["private_key"].encode(), password=password)
        public_key = private_key.public_key().public_bytes(
            serialization.Encoding.PEM, serialization.PublicFormat.SubjectPublicKeyInfo,
        ).decode()
        response = requests.post(
            f"https://graph.facebook.com/{config['graph_version']}/{config['phone_id']}/whatsapp_business_encryption",
            headers={"Authorization": f"Bearer {config['access_token']}"},
            files={"business_public_key": (None, public_key)},
            timeout=15,
        )
        response.raise_for_status()
    except (TypeError, ValueError, requests.RequestException):
        logger.exception("Meta public key registration failed")
        return False
    logger.info("Meta Flow public key registered for configured phone number")
    return True


def register(app, core):
    _init_db(core)
    _register_public_key_if_requested(_config(), app.logger)

    @app.route("/meta/webhook", methods=["GET", "POST"])
    def meta_webhook():
        config = _config()
        if request.method == "GET":
            if not config["verify_token"] or request.args.get("hub.verify_token") != config["verify_token"]:
                return "Forbidden", 403
            if request.args.get("hub.mode") != "subscribe":
                return "Forbidden", 403
            return request.args.get("hub.challenge", ""), 200
        if not config["app_secret"]:
            return "Not configured", 503
        if not _valid_signature(config["app_secret"]):
            return "Forbidden", 403
        payload = request.get_json(silent=True) or {}
        for entry in payload.get("entry", []):
            for change in entry.get("changes", []):
                value = change.get("value", {})
                if value.get("metadata", {}).get("phone_number_id") != config["phone_id"]:
                    continue
                for message in value.get("messages", []):
                    if message.get("type") != "text":
                        continue
                    if not _claim_event(core, message.get("id")):
                        continue
                    wa_id = _digits(message.get("from"))
                    text = str(message.get("text", {}).get("body") or "").strip()
                    if not wa_id or not text:
                        continue
                    sender = _sender_for(wa_id)
                    try:
                        vendor = _find_vendor(core, wa_id)
                        if text.casefold() == "bill":
                            if not vendor:
                                _send_text(config, wa_id, core.process(sender, "register"))
                            elif not config["flow_id"]:
                                _send_text(config, wa_id, "Invoice form is not configured yet.")
                            else:
                                token = _new_session(core, wa_id, vendor)
                                _send_flow(config, wa_id, token, _buyer_options(core, vendor[0]))
                        else:
                            _send_text(config, wa_id, core.process(vendor[1] if vendor else sender, text))
                    except requests.RequestException:
                        app.logger.exception("Meta message delivery failed")
        return jsonify({"success": True})

    @app.route("/meta/flow", methods=["POST"])
    def meta_flow():
        config = _config()
        if not config["private_key"] or not config["app_secret"]:
            return "Not configured", 503
        if not _valid_signature(config["app_secret"]):
            return "Invalid signature", 432
        try:
            incoming, aes_key, iv = _decrypt(config, request.get_json(force=True))
            reply = _handle_flow(core, config, incoming)
            return Response(_encrypt(reply, aes_key, iv), mimetype="text/plain")
        except (KeyError, ValueError, TypeError):
            app.logger.exception("Invalid Meta Flow request")
            return "Invalid Flow request", 400
