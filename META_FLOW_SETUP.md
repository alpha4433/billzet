# BillZet WhatsApp invoice Flow

The Meta Cloud API integration is separate from the existing Twilio `/whatsapp` route.
It runs only after the Meta environment variables below are configured. Keep all
tokens, app secrets, and private keys out of screenshots, chat, and Git.

## What it does

1. A registered vendor sends `Bill` to the Meta WhatsApp number.
2. BillZet sends the `BillZet Invoice` Flow.
3. The vendor chooses a saved buyer or enters a name. Existing buyer details
   are reused; a new buyer enters GSTIN (or `NILL`), billing address, phone,
   and a state for non-GST buyers.
4. The vendor chooses invoice date, optional separate shipping address,
   optional place of supply override, and reverse-charge status. BillZet
   derives invoice number, seller and bank details, tax, totals, and amount
   in words from its saved records and calculations.
5. The vendor chooses a saved product or enters an item and HSN/SAC code,
   quantity, unit, rate, and optional line discount. `Add another item`
   repeats the item screen without a fixed line-item limit.
6. `Finish invoice` calls BillZet's existing tax, invoice-number, storage, and
   PDF code. BillZet sends the invoice summary, PDF link, and PDF document in WhatsApp.

Only HSN/SAC codes already available in BillZet are accepted. Verify the seller,
buyer, tax codes, and generated invoice before using this for real billing.

## Meta configuration

- Upload `billzet_invoice_flow.json` to the existing `BillZet Invoice` draft in
  WhatsApp Manager > Account tools > Flows. Click **Run** and resolve any Flow
  JSON validation errors before publishing.
- A Flow belongs to a WhatsApp Business Account. When moving from Meta's test
  account to a registered production number in another account, create a new
  draft there, upload this JSON, and update `BILLZET_META_FLOW_ID` only after
  the new Flow is validated. Keep the test account's ID out of production.
- Set the Flow's endpoint URL to `https://YOUR_HOST/meta/flow` in its Endpoint
  settings. The server must be publicly reachable over HTTPS.
- Generate an RSA key pair. Register the public key for the Meta business phone
  number using WhatsApp Manager or the Cloud API encryption endpoint. Store the
  matching private PEM key only in the server's secret environment.
- The encryption public key is registered per phone number. Register it again
  for a new production phone number, then run the new Flow's endpoint health check.
- Configure the Meta app's WhatsApp messages webhook callback URL as
  `https://YOUR_HOST/meta/webhook` and subscribe to the `messages` field.
- Update `BILLZET_META_PHONE_NUMBER_ID` and a suitable production access token
  for the registered number before expecting incoming messages. The webhook
  deliberately ignores events for any other phone number ID.
- Set these server environment variables:

| Variable | Value |
| --- | --- |
| `BILLZET_META_APP_SECRET` | Meta app secret, used to verify webhook and Flow request signatures |
| `BILLZET_META_VERIFY_TOKEN` | A new random string; enter the same string in Meta webhook setup |
| `BILLZET_META_ACCESS_TOKEN` | Server-side WhatsApp Cloud API access token |
| `BILLZET_META_PHONE_NUMBER_ID` | Phone number ID from Meta's API setup |
| `BILLZET_META_FLOW_ID` | ID of the `BillZet Invoice` Flow |
| `BILLZET_META_FLOW_PRIVATE_KEY` | Private PEM key (newlines or escaped `\n`) |
| `BILLZET_META_FLOW_KEY_PASSWORD` | Optional private-key password |
| `BILLZET_META_GRAPH_VERSION` | Optional Graph API version; defaults to `v25.0` |
| `BILLZET_META_FLOW_MODE` | `draft` for test delivery, or `published` after approval |
| `BILLZET_META_REGISTER_PUBLIC_KEY` | Optional one-time `1` to register the matching public key at server startup; unset normally |
| `BILLZET_PUBLIC_BASE_URL` | Public HTTPS URL used for invoice PDF links |

### Register the public key without Render Shell

For a new production phone number, keep the existing private key in Render.
Set the production access token, phone number ID, Flow ID, and
`BILLZET_META_REGISTER_PUBLIC_KEY=1` in Render, choosing **Save only** until
all values are correct. Deploy the tested server code. At startup it derives
the matching public key in memory and posts it to Meta's
`/{phone-number-id}/whatsapp_business_encryption` endpoint. It logs success or
failure without logging the key or token. Check that Meta marks **Sign public
key** complete, then run the Flow endpoint health check. After successful
registration, set the flag to `0` or remove it and redeploy. Never paste the
private key or access token into the Flow editor or chat.

The existing database needs persistent storage in production. A fresh or
ephemeral database would lose vendors, buyers, Flow sessions, and invoices.

## Local verification

Install dependencies from `requirements.txt` and run. Set `BILLZET_TEST_TMP`
to a writable scratch folder if the repository is read-only:

```powershell
python -m unittest -v test_meta_invoice_flow.py
```

No Meta account is contacted by the tests. End-to-end delivery and Meta's Flow
JSON validation still require testing with the configured test business account.

## Security notes

- Do not use the temporary token from Meta's Try it out page in production.
- Keep the app secret, access token, and RSA private key in server secrets only.
- The Flow endpoint validates `X-Hub-Signature-256` before decrypting requests.
- A Flow token expires after 24 hours and an invoice is finalized once per token.
