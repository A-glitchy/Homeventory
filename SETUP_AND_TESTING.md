# Setup and testing checklist

## A. Google Apps Script (once)
1. Open your workbook, then **Extensions > Apps Script**.
2. Add the contents of **Code.gs** from this ZIP (replace the default `Code.gs`; there was no earlier script in the project). Save.
3. In the function dropdown pick **setup**, press **Run**, and approve the permissions. It creates the tabs `Inventory`, `ToBuy_Manual` and `Locations` and generates your token. Open **Execution log** and copy the token. (`showToken` prints it again any time.)
4. **Deploy > New deployment > Web app**. Execute as: **Me**. Who has access: **Anyone**. Deploy and copy the **Web app URL** (ends in `/exec`).
   - The token is what protects the sheet, so keep it private.
   - After any later change to Code.gs: **Deploy > Manage deployments > Edit > New version**.

## B. GitHub (new repo, so the old app stays safe)
Create a **new public repository** named `Homeventory`. Upload all files from this ZIP except `Code.gs` and this checklist (`index.html`, `sw.js`, `manifest.webmanifest`, the three icons). Then **Settings > Pages > Deploy from a branch > main / (root)**. Leave your old repo untouched. Never commit your token or web app URL; they are only typed into the app on your device.

## C. Connect the app
Open the app, tap the gear icon, paste the **web app URL** and **token** under "Inventory sync", and tap **Save & sync**. Your grocery CSV links are kept (they are stored on the device).
iPhone: Safari > Share > **Add to Home Screen**. If you already had the old icon, delete it and add it again.

## D. Testing checklist
Groceries (should behave as before)
- [ ] List, Prices and History open from the tabs under the title; search and sorting work.
- [ ] Tick an item, change qty/note, add a grocery item, add a purchase (it appears under the pending badge).
Inventory
- [ ] Add a product with decimals (1.5 kg), a unit you typed yourself, and an expiry date. It appears under its location.
- [ ] Typing a category/unit/brand you used before suggests it.
- [ ] +/- changes quantity instantly; the change shows in the Google Sheet within a moment.
- [ ] Search, location chips, Show (low stock / expiring / expired / opened) and Sort work.
- [ ] Expiry badges: past date = Expired, within 7 days = Expires in Nd.
- [ ] Edit locations: rename, add, remove.
Automatic To Buy
- [ ] Set quantity = minimum: item appears on To Buy with remaining quantity and location.
- [ ] Raise quantity above the minimum: it disappears.
- [ ] Blank minimum: never appears. Minimum 0 and quantity 0: appears.
- [ ] Tick an automatic item, enter how many you bought: inventory quantity increases; item leaves the list once above its minimum.
- [ ] Add a manual item, tick it, then "Clear done".
Sheet sync
- [ ] Change a quantity directly in the `Inventory` tab on your phone or laptop, then reopen the app (or wait for it to refresh when you switch back to it): To Buy updates.
- [ ] Type a new row in `Inventory` with no ID; after the next app sync the ID column fills itself.
- [ ] Turn on airplane mode, change a quantity (banner says it will retry), turn it off: the change reaches the sheet.

## E. If inventory shows "Not synced"
Open the gear icon > **Test connection**. It checks, in order: URL shape, whether this device can reach Google, whether the reply gets through (permissions), the token, the deployed script version, and the inventory tabs. Each failed line says what to fix.
Quick manual check: paste the web app URL into a browser tab. You should see `{"ok":true,"info":"Homeventory backend is running.","version":"hv-2026-12-02.1"}`. A Google sign-in page means access is not set to **Anyone**.
After pasting a new Code.gs: **Deploy > Manage deployments > Edit > New version > Deploy** (the URL stays the same).
