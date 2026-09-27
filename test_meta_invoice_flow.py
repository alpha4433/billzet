import importlib
import gc
import base64
import hashlib
import hmac
import json
import os
import re
import sqlite3
import sys
import unittest
import uuid
from contextlib import closing
from unittest.mock import Mock, patch

from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import padding, rsa
from cryptography.hazmat.primitives.ciphers.aead import AESGCM


SOURCE = os.environ.get("BILLZET_SOURCE", os.path.dirname(__file__))
sys.path.insert(0, SOURCE)
sys.path.insert(0, os.path.dirname(__file__))


class MetaInvoiceFlowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        test_tmp = os.environ.get("BILLZET_TEST_TMP", os.path.join(os.path.dirname(__file__), "tmp"))
        os.makedirs(test_tmp, exist_ok=True)
        cls.db_path = os.path.join(test_tmp, f"meta_flow_{uuid.uuid4().hex}.db")
        os.environ["BILLZET_DB_FILE"] = cls.db_path
        os.environ["BILLZET_OLLAMA_URL"] = "http://127.0.0.1:9"
        cls.core = importlib.import_module("billzet")
        cls.flow = importlib.import_module("meta_invoice_flow")
        cls.flow._init_db(cls.core)
        cls.core.save_vendor("whatsapp:+919999999999", "Test Seller", "22ABCDE1234F1Z5", "9999999999", "")
        cls.vendor = cls.core.get_vendor("whatsapp:+919999999999")
        cls.core.save_hsn_code("8471", "Computers", 9, 9)

    @classmethod
    def tearDownClass(cls):
        gc.collect()
        os.remove(cls.db_path)

    def setUp(self):
        self.token = self.flow._new_session(self.core, "919999999999", self.vendor)
        self.config = {"access_token": "test", "phone_id": "123", "flow_id": "456", "graph_version": "v25.0", "flow_mode": "draft"}

    def exchange(self, screen, data):
        return self.flow._handle_flow(self.core, self.config, {
            "action": "data_exchange", "screen": screen, "data": data, "flow_token": self.token,
        })

    def test_more_than_five_items_use_one_loop_and_one_invoice(self):
        self.assertEqual(self.exchange("BUYER", {"buyer_name": "New Buyer"})["screen"], "BUYER_DETAILS")
        self.assertEqual(self.exchange("BUYER_DETAILS", {
            "gstin": "NILL", "phone": "8888888888", "billing_address": "Main Road, Raipur", "state_code": "22",
        })["screen"], "INVOICE")
        self.assertEqual(self.exchange("INVOICE", {"invoice_date": "today", "reverse_charge": "No"})["screen"], "ITEM")
        calls = []

        def build(parsed, gstin, sender, vendor):
            calls.append((parsed, gstin, sender, vendor))
            return "Bill ready!\nPDF Download: https://example.test/bill/test"

        with patch.object(self.core, "_build_bill", side_effect=build), patch.object(self.flow, "Thread"):
            for count in range(1, 8):
                response = self.exchange("ITEM", {
                    "item_count": str(count), "item_name": f"Computer {count}", "hsn_code": "8471",
                    "qty": "2", "rate": "100", "discount": "0", "unit": "NOS",
                    "next_step": "finish" if count == 7 else "add",
                })
                self.assertEqual(response["screen"], "SUCCESS" if count == 7 else "ITEM")
            self.assertEqual(len(calls), 1)
            self.assertEqual(len(calls[0][0]["items"]), 7)
            self.assertEqual(calls[0][1], "UNREGISTERED")
            self.assertEqual(self.core.get_buyer("New Buyer", self.vendor[0])[8], "22")
            again = self.exchange("ITEM", {"item_count": "7"})
            self.assertEqual(again["screen"], "SUCCESS")
            self.assertEqual(len(calls), 1)

    def test_existing_buyer_skips_details_and_stale_item_is_not_duplicated(self):
        self.core.save_buyer("Repeat Buyer", "UNREGISTERED", self.vendor[0],
                             phone="8888888888", billing_address="Market Road, Raipur",
                             state="Chhattisgarh", state_code="22")
        buyer_id = self.core.get_buyer("Repeat Buyer", self.vendor[0])[0]
        self.assertEqual(self.exchange("BUYER", {"buyer_choice": str(buyer_id)})["screen"], "INVOICE")
        self.assertEqual(self.exchange("INVOICE", {"reverse_charge": "No"})["screen"], "ITEM")
        item = {"item_count": "1", "item_name": "Computer", "hsn_code": "8471",
                "qty": "1", "rate": "100", "discount": "", "unit": "", "next_step": "add"}
        self.exchange("ITEM", item)
        response = self.exchange("ITEM", item)
        self.assertEqual(response["data"]["item_count"], "2")
        state = self.flow._session(self.core, self.token)
        self.assertEqual(len(json.loads(state["items_json"])), 1)

    def test_rejects_invalid_amount_and_unknown_hsn(self):
        self.exchange("BUYER", {"buyer_name": "Bad Hsn"})
        self.exchange("BUYER_DETAILS", {"gstin": "NILL", "phone": "8888888888", "billing_address": "Main Road", "state_code": "22"})
        self.exchange("INVOICE", {"reverse_charge": "No"})
        base = {"item_count": "1", "item_name": "Computer", "hsn_code": "9999", "qty": "1",
                "rate": "100", "discount": "0", "unit": "NOS", "next_step": "add"}
        self.assertIn("HSN", self.exchange("ITEM", base)["data"]["error"])
        base["hsn_code"] = "8471"
        base["qty"] = "nan"
        self.assertIn("quantity", self.exchange("ITEM", base)["data"]["error"])

    def test_invalid_date_is_not_silently_changed_to_today(self):
        self.exchange("BUYER", {"buyer_name": "Date Buyer"})
        response = self.exchange("INVOICE", {"invoice_date": "31.02.26", "reverse_charge": "No"})
        self.assertIn("valid invoice date", response["data"]["error"])
        response = self.exchange("INVOICE", {"invoice_date": "2026-02-31", "reverse_charge": "No"})
        self.assertIn("valid invoice date", response["data"]["error"])

    def test_calendar_date_is_stored_in_invoice_format(self):
        self.exchange("BUYER", {"buyer_name": "Date Buyer"})
        response = self.exchange("INVOICE", {"invoice_date": "2026-09-27", "reverse_charge": "No"})
        self.assertEqual(response["screen"], "ITEM")
        self.assertEqual(self.flow._session(self.core, self.token)["invoice_date"], "27.09.26")

    def test_optional_invoice_number_is_validated_and_saved(self):
        self.exchange("BUYER", {"buyer_name": "Number Buyer"})
        for number in ("BAD_1", "12345678901234567", "BAD/", "../BAD"):
            response = self.exchange("INVOICE", {"invoice_no": number, "reverse_charge": "No"})
            self.assertIn("Invoice number", response["data"]["error"])
        response = self.exchange("INVOICE", {"invoice_no": "ab/26-27/001", "reverse_charge": "No"})
        self.assertEqual(response["screen"], "ITEM")
        options = json.loads(self.flow._session(self.core, self.token)["options_json"])
        self.assertEqual(options["invoice_no"], "AB/26-27/001")
        with self.core.db_connect() as conn:
            conn.execute("INSERT INTO bills(invoice_no) VALUES(?)", ("AB/26-27/001",))
        response = self.exchange("INVOICE", {"invoice_no": "ab/26-27/001", "reverse_charge": "No"})
        self.assertIn("already used", response["data"]["error"])
        response = self.exchange("INVOICE", {"invoice_no": "", "reverse_charge": "No"})
        self.assertEqual(response["screen"], "ITEM")
        self.assertEqual(json.loads(self.flow._session(self.core, self.token)["options_json"])["invoice_no"], "")

    def test_custom_number_does_not_consume_automatic_sequence(self):
        self.core.save_buyer("Numbered Buyer", "UNREGISTERED", self.vendor[0],
                             phone="8888888888", billing_address="Main Road, Raipur",
                             state="Chhattisgarh", state_code="22")
        parsed = {"buyer_name": "Numbered Buyer", "date": "27.09.26", "invoice_no": "TEST/26-27/7",
                  "items": [{"item": "Computer", "hsn_code": "8471", "qty": 1, "rate": 100,
                             "discount": 0, "unit": "PCS"}]}
        with patch.object(self.core, "get_next_invoice_no") as next_number, \
             patch.object(self.core, "make_pdf", return_value="test.pdf"), \
             patch.object(self.core, "save_bill") as save:
            result = self.core._build_bill(parsed, "UNREGISTERED", "whatsapp:+919999999999", self.vendor)
        next_number.assert_not_called()
        self.assertIn("Invoice: TEST/26-27/7", result)
        self.assertEqual(save.call_args.args[0]["invoice_no"], "TEST/26-27/7")
        self.assertTrue(save.call_args.args[0]["pdf_file_id"])

    def test_saved_buyer_and_product_options_are_vendor_scoped(self):
        self.core.save_buyer("Option Buyer", "22ABCDE1234F1Z5", self.vendor[0],
                             phone="8888888888", billing_address="Main Road, Raipur")
        self.core.save_vendor_product(self.vendor[0], "Laptop", "8471", "PCS")
        buyer_screen = self.flow._handle_flow(self.core, self.config, {"action": "INIT", "flow_token": self.token})
        self.assertIn("Option Buyer", [row["title"] for row in buyer_screen["data"]["buyer_options"]])
        buyer_id = self.core.get_buyer("Option Buyer", self.vendor[0])[0]
        self.assertEqual(self.exchange("BUYER", {"buyer_choice": str(buyer_id)})["screen"], "INVOICE")
        item_screen = self.exchange("INVOICE", {"reverse_charge": "No"})
        products = item_screen["data"]["product_options"]
        product_id = next(row["id"] for row in products if row["title"] == "Laptop")
        item = self.flow._parse_item(self.core, {"product_choice": product_id, "qty": "2", "rate": "100"}, self.vendor[0])
        self.assertEqual((item["item"], item["hsn_code"], item["unit"]), ("Laptop", "8471", "PCS"))
        with self.assertRaisesRegex(ValueError, "saved product"):
            self.flow._parse_item(self.core, {"product_choice": "999999", "qty": "2", "rate": "100"}, self.vendor[0])

    def test_invoice_options_reach_bill_calculation(self):
        self.core.save_buyer("Interstate Buyer", "27ABCDE1234F1Z5", self.vendor[0],
                             phone="8888888888", billing_address="Market Road, Mumbai", state="Maharashtra", state_code="27")
        self.exchange("BUYER", {"buyer_name": "Interstate Buyer"})
        self.exchange("INVOICE", {"invoice_date": "27.09.26", "shipping_address": "Other Road, Pune",
                                  "place_of_supply_code": "22", "reverse_charge": "Yes"})
        state = self.flow._session(self.core, self.token)
        options = json.loads(state["options_json"])
        self.assertEqual(options["shipping_address"], "Other Road, Pune")
        buyer = self.core.get_buyer("Interstate Buyer", self.vendor[0])
        parsed = {"date": state["invoice_date"], "buyer_name": "Interstate Buyer",
                  "items": [{"item": "Laptop", "hsn_code": "8471", "qty": 1, "rate": 100, "discount": 0, "unit": "PCS"}], **options}
        bill = self.core.calculate(parsed, buyer[2], "TEST-001", vendor=self.vendor, buyer=buyer)
        self.assertEqual(bill["place_of_supply_code"], "22")
        self.assertEqual(bill["reverse_charge"], "Yes")
        self.assertEqual((bill["cgst"], bill["sgst"], bill["igst"]), (9.0, 9.0, 0.0))

    def test_non_gst_buyer_requires_state(self):
        self.exchange("BUYER", {"buyer_name": "No Gst Buyer"})
        response = self.exchange("BUYER_DETAILS", {
            "gstin": "NILL", "phone": "8888888888", "billing_address": "Market Road, Pune",
        })
        self.assertIn("state", response["data"]["error"])

    def test_existing_non_gst_buyer_without_state_requires_place_of_supply(self):
        self.core.save_buyer("Old Buyer", "UNREGISTERED", self.vendor[0],
                             phone="8888888888", billing_address="Market Road, Raipur")
        self.exchange("BUYER", {"buyer_name": "Old Buyer"})
        response = self.exchange("INVOICE", {"reverse_charge": "No"})
        self.assertIn("place of supply", response["data"]["error"])
        self.assertEqual(self.exchange("INVOICE", {"place_of_supply_code": "22", "reverse_charge": "No"})["screen"], "ITEM")

    def test_flow_json_matches_endpoint_contract(self):
        with open(os.path.join(os.path.dirname(__file__), "billzet_invoice_flow.json"), encoding="utf-8") as source:
            flow_json = json.load(source)
        self.assertEqual(flow_json["routing_model"]["BUYER"], ["BUYER_DETAILS", "INVOICE"])
        self.assertEqual(flow_json["routing_model"]["INVOICE"], ["ITEM"])
        buyer = next(screen for screen in flow_json["screens"] if screen["id"] == "BUYER")
        invoice = next(screen for screen in flow_json["screens"] if screen["id"] == "INVOICE")
        item = next(screen for screen in flow_json["screens"] if screen["id"] == "ITEM")
        self.assertIn("buyer_options", buyer["data"])
        self.assertIn("product_options", item["data"])
        date_field = next(child for child in invoice["layout"]["children"][0]["children"] if child.get("name") == "invoice_date")
        self.assertEqual(date_field["type"], "DatePicker")
        number_field = next(child for child in invoice["layout"]["children"][0]["children"] if child.get("name") == "invoice_no")
        self.assertFalse(number_field["required"])
        self.assertEqual(item["layout"]["children"][0]["children"][-2]["data-source"][0]["id"], "add")
        for screen in flow_json["screens"]:
            form = screen["layout"]["children"][0]
            fields = {child["name"] for child in form.get("children", []) if "name" in child}
            def inspect(value):
                if isinstance(value, dict):
                    if value.get("type") in ("TextInput", "TextArea", "Dropdown"):
                        self.assertLessEqual(len(value["label"]), 20)
                    for nested in value.values():
                        inspect(nested)
                elif isinstance(value, list):
                    for nested in value:
                        inspect(nested)
                elif isinstance(value, str):
                    for field in re.findall(r"\$\{data\.([A-Za-z_]+)\}", value):
                        self.assertIn(field, screen["data"])
                    for field in re.findall(r"\$\{form\.([A-Za-z_]+)\}", value):
                        self.assertIn(field, fields)
            inspect(screen["layout"])

    def test_existing_session_table_is_migrated(self):
        path = os.path.join(os.path.dirname(self.db_path), f"migration_{uuid.uuid4().hex}.db")
        with closing(sqlite3.connect(path)) as conn, conn:
            conn.execute("""CREATE TABLE meta_invoice_flows (
                token TEXT PRIMARY KEY, sender TEXT NOT NULL, vendor_id INTEGER NOT NULL,
                buyer_name TEXT NOT NULL DEFAULT '', invoice_date TEXT NOT NULL DEFAULT '',
                buyer_json TEXT NOT NULL DEFAULT '{}', items_json TEXT NOT NULL DEFAULT '[]',
                status TEXT NOT NULL DEFAULT 'open', result TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)""")
        class OldCore:
            @staticmethod
            def db_connect():
                return sqlite3.connect(path)
        try:
            self.flow._init_db(OldCore)
            with closing(sqlite3.connect(path)) as conn:
                columns = {row[1] for row in conn.execute("PRAGMA table_info(meta_invoice_flows)")}
            self.assertIn("options_json", columns)
        finally:
            os.remove(path)

    def test_encrypted_flow_round_trip(self):
        key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
        private_pem = key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                        serialization.NoEncryption()).decode()
        aes_key = AESGCM.generate_key(bit_length=128)
        iv = bytes(range(16))
        payload = {"action": "ping"}
        encrypted_key = key.public_key().encrypt(aes_key, padding.OAEP(
            mgf=padding.MGF1(algorithm=hashes.SHA256()), algorithm=hashes.SHA256(), label=None))
        body = {"encrypted_aes_key": base64.b64encode(encrypted_key).decode(),
                "encrypted_flow_data": base64.b64encode(AESGCM(aes_key).encrypt(iv, json.dumps(payload).encode(), None)).decode(),
                "initial_vector": base64.b64encode(iv).decode()}
        result, recovered_key, recovered_iv = self.flow._decrypt({"private_key": private_pem, "key_password": ""}, body)
        self.assertEqual(result, payload)
        reply = {"data": {"status": "active"}}
        encrypted_reply = self.flow._encrypt(reply, recovered_key, recovered_iv)
        flipped_iv = bytes(byte ^ 0xFF for byte in iv)
        self.assertEqual(json.loads(AESGCM(aes_key).decrypt(flipped_iv, base64.b64decode(encrypted_reply), None)), reply)

    def test_public_key_registration_is_opt_in_and_uses_matching_key(self):
        key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
        private_pem = key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                        serialization.NoEncryption()).decode()
        config = {**self.config, "private_key": private_pem, "key_password": ""}
        logger = Mock()
        with patch.dict(os.environ, {"BILLZET_META_REGISTER_PUBLIC_KEY": "0"}), patch.object(self.flow.requests, "post") as post:
            self.assertFalse(self.flow._register_public_key_if_requested(config, logger))
            post.assert_not_called()
        with patch.dict(os.environ, {"BILLZET_META_REGISTER_PUBLIC_KEY": "1"}), patch.object(self.flow.requests, "post") as post:
            self.assertTrue(self.flow._register_public_key_if_requested(config, logger))
            self.assertEqual(post.call_args.args[0], "https://graph.facebook.com/v25.0/123/whatsapp_business_encryption")
            public_pem = post.call_args.kwargs["files"]["business_public_key"][1].encode()
            public_key = serialization.load_pem_public_key(public_pem)
            self.assertEqual(public_key.public_numbers(), key.public_key().public_numbers())
            self.assertEqual(post.call_args.kwargs["headers"]["Authorization"], "Bearer test")

    def test_public_key_registration_rejects_incomplete_configuration(self):
        with patch.dict(os.environ, {"BILLZET_META_REGISTER_PUBLIC_KEY": "1"}), patch.object(self.flow.requests, "post") as post:
            self.assertFalse(self.flow._register_public_key_if_requested(self.config, Mock()))
            post.assert_not_called()

    def test_webhook_event_is_claimed_once(self):
        self.assertTrue(self.flow._claim_event(self.core, "wamid.unique-test"))
        self.assertFalse(self.flow._claim_event(self.core, "wamid.unique-test"))

    def test_invoice_delivery_includes_pdf_document(self):
        result = "Bill ready!\nPDF Download - send to client:\nhttps://example.test/bill/abc_123"
        with patch.object(self.flow, "_api_message") as send:
            self.flow._deliver_invoice(self.config, "919999999999", result, self.core.app.logger)
        self.assertEqual(send.call_count, 2)
        self.assertEqual(send.call_args_list[0].args[2]["type"], "text")
        self.assertEqual(send.call_args_list[1].args[2]["document"]["link"], "https://example.test/bill/abc_123")

    def test_dashboard_vendor_can_use_whatsapp_without_chat_registration(self):
        self.core.save_vendor("ca_added_8888888888", "Dashboard Seller", "UNREGISTERED", "8888888888", "")
        vendor = self.core.get_vendor("ca_added_8888888888")
        self.assertEqual(self.flow._find_vendor(self.core, "918888888888")[0], vendor[0])

        def webhook_message(body):
            payload = json.dumps({"entry": [{"changes": [{"value": {
                "metadata": {"phone_number_id": "123"},
                "messages": [{"id": "wamid." + uuid.uuid4().hex, "from": "918888888888",
                              "type": "text", "text": {"body": body}}],
            }}]}]}).encode()
            signature = "sha256=" + hmac.new(b"secret-test", payload, hashlib.sha256).hexdigest()
            return self.core.app.test_client().post("/meta/webhook", data=payload,
                headers={"X-Hub-Signature-256": signature, "Content-Type": "application/json"})

        with patch.dict(os.environ, {"BILLZET_META_APP_SECRET": "secret-test",
                                  "BILLZET_META_PHONE_NUMBER_ID": "123", "BILLZET_META_FLOW_ID": "456"}):
            with patch.object(self.core, "process", return_value="Registered vendor") as process, \
                 patch.object(self.flow, "_send_text") as send_text:
                self.assertEqual(webhook_message("status").status_code, 200)
                process.assert_called_once_with(vendor[1], "status")
                send_text.assert_called_once()
            with patch.object(self.flow, "_send_flow") as send_flow:
                self.assertEqual(webhook_message("Bill").status_code, 200)
                send_flow.assert_called_once()
                self.assertEqual(send_flow.call_args.args[1], "918888888888")

        self.core.save_vendor("ca_added_duplicate", "Duplicate Seller", "UNREGISTERED", "8888888888", "")
        self.assertIsNone(self.flow._find_vendor(self.core, "918888888888"))

    def test_public_chat_is_an_interactive_preview(self):
        client = self.core.app.test_client()
        chat = client.get("/chat")
        self.assertEqual(chat.status_code, 200)
        self.assertIn(b"Interactive preview only", chat.data)
        self.assertIn(b"No invoice, PDF, or vendor record is created", chat.data)
        self.assertIn(b'id="invoice-date" type="date"', chat.data)
        self.assertNotIn(b"fetch('/test'", chat.data)
        landing = client.get("/")
        self.assertEqual(landing.status_code, 200)
        self.assertIn(b"Try the guided chat", landing.data)

    def test_registered_webhook_verifies_challenge_and_signature(self):
        with patch.dict(os.environ, {"BILLZET_META_VERIFY_TOKEN": "verify-test",
                                  "BILLZET_META_APP_SECRET": "secret-test"}):
            client = self.core.app.test_client()
            challenge = client.get("/meta/webhook?hub.mode=subscribe&hub.verify_token=verify-test&hub.challenge=1234")
            self.assertEqual(challenge.status_code, 200)
            self.assertEqual(challenge.text, "1234")
            self.assertEqual(client.get("/meta/webhook?hub.mode=subscribe&hub.verify_token=wrong").status_code, 403)
            payload = b'{"entry": []}'
            self.assertEqual(client.post("/meta/webhook", data=payload).status_code, 403)
            signature = "sha256=" + hmac.new(b"secret-test", payload, hashlib.sha256).hexdigest()
            response = client.post("/meta/webhook", data=payload,
                                   headers={"X-Hub-Signature-256": signature, "Content-Type": "application/json"})
            self.assertEqual(response.status_code, 200)


if __name__ == "__main__":
    unittest.main()
