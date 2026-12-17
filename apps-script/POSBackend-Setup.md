# Retail POS V2.104 — Central Google Sheets backend

This release adds an opt-in central database to the existing **Hei Designs Pre-Orders** spreadsheet. It preserves the previous customer-facing PreOrders sheet and Apps Script customer form.

## Deploy

1. Back up your current Apps Script project (including its existing Code.gs and Customer.html) and download a JSON database backup from your most up-to-date POS device. Do not initialize from another device's empty or old database.
2. Open the existing Apps Script project attached to Hei Designs Pre-Orders. Create a new script file named `POSBackend` and paste the contents of [POSBackend.gs](POSBackend.gs) into it. Keep the original Code.gs, Customer.html, script properties (including ADMIN_KEY and GOOGLE_MAPS_API_KEY), and deployment access unchanged.
3. In your existing Code.gs, immediately after `lock.waitLock(10000);` **inside doPost(e)** (after the ADMIN_KEY check), add:
   ```js
   if (['posLoad', 'posInitialize', 'posCommit'].includes(req.action)) {
     return json_(posBackend_(req));
   }
   ```
   Do not add this dispatch to doGet, submitCustomer, or any other public function. The existing authentication and lock are required.
4. Save. Select **Deploy → Manage deployments → Edit the existing web app → New version → Deploy**. Retain the same web app URL and execution/access configuration. Do not create a different deployment URL.
5. Refresh Retail POS to V2.104. On the device containing the correct current local database, click **Connect Google Sheets backend**, enter the existing ADMIN_KEY if requested, and confirm initialisation if the central database is new. A local JSON backup is downloaded before initialisation. If existing online active orders do not match this local database, initialisation stops; restore the correct local backup first.
6. On additional devices, open V2.104 and connect with the same admin key. Choose loading the existing central database, not initializing a different database. The old browser data is downloaded before replacement on first connection.
7. Test using a small non-production sale, packing completion, customer QR, payment receipt, and refresh on the second device. Verify correct records appear in the named spreadsheet tabs. Do not use old POS versions or continue independent local-only checkout on a second device.

## Tabs
- POS State A and B: checksummed, compressed, chunked full POS database (authoritative). Do not edit these tabs.
- POS Products, POS Sales, POS Sales Items, POS Pre-Orders, POS Payments, POS Packing, POS Discounts, POS Settings: automatically regenerated readable views; don't enter edits directly here.
- POS Audit Log: revision, mutation ID, time, device identifier, operation, and entity-level change summary.
- PreOrders: existing customer-request, customer submission, email/receipt data. Its schema and customer-link behavior remain intact.

Embedded product images and bank QR images remain in the full state rather than long image strings in reporting cells. Prices are stored as integer cents in the authoritative state and displayed in RM in reports.

## Safety and limits
- All central mutations use the existing ADMIN_KEY and script lock plus an expected state revision. A stale device cannot silently overwrite a newer write.
- With central mode activated, no disconnected writes are accepted. The last loaded browser database remains available as a cache. Failed or ambiguous saves can be retried with the same mutation ID or checked before repeating the action.
- Auto-refresh runs every 10 seconds in checkout/history/pre-orders/packing when the browser has no active checkout or pending operation. A conflict requires refreshing/reviewing checkout and payment before retrying. This is not real-time collaborative editing.
- Keep Google Drive backups enabled and store the ADMIN_KEY securely. The current shared key is not individual staff authentication.
- This is a small-store snapshot backend: a full snapshot and reporting refresh per mutation, compressed 30,000-character chunks, maximum 8 MB uncompressed JSON. Apps Script/Sheets performance and quotas need monitoring. This is not a transactional SQL database; a failure during updates across tabs may require retry/repair. Canonical state remains separate from reporting views.
- Clearing all sales/pre-orders still clears the existing online customer-order sheet; the audit log, products and settings remain. Historical Drive backups or Sheets version history may still retain older records.
- Existing online voided PO references are archived together with the POS reset in central mode. Active online PO orders prevent PO numbering from restarting. Customer form and receipt records for voided orders remain.
- No live deployment, Internet/browser test, or production sheet migration has been performed by the code author. Run the smoke test before using for real sales.
