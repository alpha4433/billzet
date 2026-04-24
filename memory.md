# BillFlow Working Memory

Last updated: 2026-04-03

## Current approach

We are intentionally working step by step to save tokens and reduce churn.
We will finish one concrete task first, then move to the next, then plan again.
Immediate next input will come from CA discussions about invoice format, compliance corrections, and practical workflow expectations.

## User-ranked problem analysis

### Critical

1. Regex parser is the biggest product liability.
The current flow depends on parsing free-form Hindi/English WhatsApp messages reliably, but regex against natural vendor language is brittle. Real-world variations are likely to fail. Before CA outreach or scaling, we need actual parse success-rate data from real vendor messages, not only internal test strings.

2. GST compliance is unverified.
Documentation already admits that the bill format is not yet confirmed as GST-valid by a CA. Until a CA signs off on the invoice structure and required fields for filing workflows like GSTR-1, BillFlow is a PDF generator, not a production billing product.

3. Default HSN `99999999` is a serious compliance and trust problem.
Using a generic fallback HSN for all bills can create audit risk, mismatches, and loss of confidence from CAs and vendors. Product- or vendor-level HSN setup is required before serious rollout.

4. Invoice numbering is non-compliant.
Invoice numbering must be sequential per GSTIN and per financial year. The current global counter model is not acceptable for production GST use.

### Important

5. Registration state is stored in in-memory `REGISTERING`.
If the server restarts mid-registration, vendor onboarding progress is lost. Registration state should be persisted in the database.

6. SHA-256 is being used for password hashing.
This is not appropriate for user passwords in a production system. We should replace it with `bcrypt` or `argon2`.

7. PDF tokens never expire.
Long-lived tokenized access is a security risk. Token expiry and probably revocation should be added before production use.

8. Single-file `billflow.py` architecture will become a bottleneck.
This is acceptable for prototyping, but should not continue growing much further if we want maintainability, testability, and team velocity.

### Business model questions

9. Pricing model has structural tension.
The CA drives adoption, but the vendor pays while the CA gets the dashboard free. This may create pushback unless there is a CA incentive, referral share, or premium CA tier with real value.

10. WhatsApp / Twilio costs need a real unit-economics model.
Messaging costs can materially affect margins as vendor count grows. This should be modeled using realistic bill volume assumptions before fundraising or aggressive rollout.

11. Missing IGST support limits addressable market early.
Inter-state sales are common, and those transactions require IGST handling. Without that, the product is immediately constrained for many real vendors.

## Operating rule for next phase

Next step is not implementation. Next step is CA validation:

- invoice format and mandatory fields
- GST treatment expectations
- invoice numbering expectations
- HSN/product setup expectations
- whether the CA wants BillFlow to stay narrow (billing capture) or extend toward accounting workflows

After the CA visit, we will convert findings into:

1. must-fix before pilot
2. must-fix before paid rollout
3. can wait until later scale

## CA meeting notes - 2026-04-03

The CA indicated willingness to provide a client for pilot use if the product is updated according to practical filing needs.
This creates a near-term path to the first paying customer if the pilot succeeds.

### New requests from CA

1. Support structured sales export for compliance work.
Need to evaluate JSON export for all sales reports so vendor or CA can use monthly or quarterly data for GSTR-1 workflows, ideally alongside Excel.

2. Update invoice format to standard GST expectations.
A professional GST invoice template PDF was provided as reference and needs to be reconciled against mandatory GST invoice fields and CA expectations.

3. Add purchase-side capability.
Need either:
- manual purchase upload support, or
- direct fetch from GST ecosystem where legally and technically feasible,
so that the platform can provide a consolidated compliance view.

4. Verify GST details and HSN.
Need to determine what can be verified directly from public GST / IRP tools versus what requires authenticated GSTN / GSP integration.

### Product strategy implication

If BillFlow completes reliable sales capture plus CA-usable export, invoice compliance, purchase ingestion, and GST/HSN verification, it becomes much closer to a usable compliance workflow product rather than only a bill generator.
