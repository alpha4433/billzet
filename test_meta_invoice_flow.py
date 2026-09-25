import importlib
import gc
import base64
import hashlib
import hmac
import json
import os
import sys
import unittest
import uuid
from unittest.mock import patch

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
        self.assertEqual(self.exchange("BUYER", {"buyer_name": "New Buyer", "invoice_date": "today"})["screen"], "BUYER_DETAILS")
        self.assertEqual(self.exchange("BUYER_DETAILS", {
            "gstin": "NILL", "phone": "8888888888", "billing_address": "Main Road, Raipur",
        })["screen"], "ITEM")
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
            again = self.exchange("ITEM", {"item_count": "7"})
            self.assertEqual(again["screen"], "SUCCESS")
            self.assertEqual(len(calls), 1)

    def test_existing_buyer_skips_details_and_stale_item_is_not_duplicated(self):
        self.core.save_buyer("Repeat Buyer", "UNREGISTERED", self.vendor[0],
                             phone="8888888888", billing_address="Market Road, Raipur")
        self.assertEqual(self.exchange("BUYER", {"buyer_name": "Repeat Buyer"})["screen"], "ITEM")
        item = {"item_count": "1", "item_name": "Computer", "hsn_code": "8471",
                "qty": "1", "rate": "100", "discount": "", "unit": "", "next_step": "add"}
        self.exchange("ITEM", item)
        response = self.exchange("ITEM", item)
        self.assertEqual(response["data"]["item_count"], "2")
        state = self.flow._session(self.core, self.token)
        self.assertEqual(len(json.loads(state["items_json"])), 1)

    def test_rejects_invalid_amount_and_unknown_hsn(self):
        self.exchange("BUYER", {"buyer_name": "Bad Hsn"})
        self.exchange("BUYER_DETAILS", {"gstin": "NILL", "phone": "8888888888", "billing_address": "Main Road"})
        base = {"item_count": "1", "item_name": "Computer", "hsn_code": "9999", "qty": "1",
                "rate": "100", "discount": "0", "unit": "NOS", "next_step": "add"}
        self.assertIn("HSN", self.exchange("ITEM", base)["data"]["error"])
        base["hsn_code"] = "8471"
        base["qty"] = "nan"
        self.assertIn("quantity", self.exchange("ITEM", base)["data"]["error"])

    def test_invalid_date_is_not_silently_changed_to_today(self):
        response = self.exchange("BUYER", {"buyer_name": "Date Buyer", "invoice_date": "31.02.26"})
        self.assertIn("DD.MM.YY", response["data"]["error"])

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
