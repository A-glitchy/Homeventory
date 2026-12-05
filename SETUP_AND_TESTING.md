# Homeventory v2: update and migration guide

Nothing is deleted at any step. Your original columns (Quantity, Min quantity, Opened) stay exactly as they are.

## 1. Update Apps Script
1. Extensions > Apps Script. Replace the contents of `Code.gs` with the new `Code.gs`. Save.
2. **Deploy > Manage deployments > pencil icon > Version: New version > Deploy.** (The URL stays the same.)
   Until you do this, the app will say "Missing column(s)" or "Unknown operation": that is expected.

## 2. Back up and prepare (changes no stock numbers)
1. In the function dropdown choose **v2_prepare** and press Run (approve if asked).
2. It creates a tab named `Inventory_backup_YYYY-MM-DD_HHMM` (an exact copy), adds four columns to the right of `Inventory` (Unopened qty, Opened qty, Restock basis, Restock at), and builds a `Migration_Preview` tab.
3. Open `Migration_Preview`. Each row shows your original text and what it would become:
   - **Clear**: the text states the numbers explicitly (for example "4 unopened" or "2 unopened; 1 opened"). Ticked by default.
   - **Review**: a reasonable but unstated assumption. Unticked. Tick it only if you agree.
   - **Check**: ambiguous text (for example "500 ml, 1 opened" or "1 unopened; 1 opened nearly full"). Never applied. You fix these in the app: the card shows a **Check quantity** badge and your original text.
   You can edit the proposed numbers in the preview before applying.

## 3. Apply
Run **v2_apply**. It fills only the new columns, only where they are empty, and only for ticked rows. It is safe to run twice.

## 4. GitHub
Replace `index.html` and `sw.js` in your Homeventory repo. Keep the other files. Open the app, then close and reopen it once so the new version loads.

## 5. Review each product's restock rule
Nothing is reminding you yet unless an old minimum existed. Tap a product > More details > "Remind me when [Unopened/Opened] reaches [number]". Leave it blank for no reminder.

## Testing checklist
- [ ] Tuna shows 4 unopened, 0 opened.
- [ ] Set tuna to remind at 1 unopened: it turns yellow at 1 and red at 0, and appears on To Buy.
- [ ] "Open one" moves 1 from Unopened to Opened. Opened "−" lowers Opened. Nothing goes below 0.
- [ ] A product with a "Check quantity" badge refuses +/− until you set the numbers.
- [ ] Type text such as "4 cans" into an Unopened qty cell in the sheet: the app shows "?" and Check quantity and never overwrites it.
- [ ] Change a quantity in the sheet, then tap + in the app on that product: the app refuses and refreshes instead of overwriting.
- [ ] Quick Add (＋): name, location, unopened, unit. "Save & add another" keeps the location.
- [ ] To Buy: tick an automatic item and enter how many unopened you bought; stock updates. Add a manual item that already exists in Inventory: you get a warning with "Add anyway".

If inventory shows "Not synced", open the gear icon > Test connection.
