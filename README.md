## v99 — Voice: several items in one breath + same name in two places
- Say several items without pausing: “Repairs Activa 500 Petrol Activa 200” becomes two entries. Each amount (with its rupees / cash / UPI / credit words) ends an entry; a spoken date applies to the ones after it. Dates and quantities (5 kg, 1.5 litres) are not treated as amounts.
- When the same last-level name exists in two places (Activa under Repairs and under Petrol), say the word that tells them apart (any level above it: sub-head, sub-sub-head, level 4 …). It now picks the right branch and does not leave that word in the description.
- If you say only the shared name (“Activa 500”) the app no longer guesses: it shows “Choose a category” so you pick the right one.
- Tip: say the name first and the amount last for each item.

## v98 — Dynamic levels (Grocery and Other)
- Both Grocery and Other now go as deep as you like (up to 8 levels): Head › Sub-head › Sub-sub-head › Sub-sub-sub-head › Level 5 › Level 6 … e.g. Groceries › Provisions › Shop name › Balaji Anna Shop › Counter 2.
- Forms (Grocery tab, voice-tab manual entry, Other tab, EDIT dialog): after the sub-sub-head, a new dropdown appears for every level that has items, one under the other, and stops at the last level.
- Add a level: choose the item you want to add under, type the name in “NEW LEVEL UNDER …” (the label shows the exact path) and tap ＋ ADD NEXT LEVEL. Or use EDIT / RENAME / DELETE HEADS: every item, at every depth, has an ADD row, RENAME and DELETE.
- Renaming any level updates every saved expense below it (and credit dues). An item whose level or descendants have saved expenses cannot be deleted.
- Voice: say the last-level name (e.g. “Balaji Anna Shop 500 cash”). Other tab voice also picks the deepest spoken match.
- Lists, Analytics, CSV (new “Sub-sub-subcategory” column holds the full 4+ path) and PDF reports show the full path.
- ARRANGE HEADS & SUB-HEADS no longer flattens entries already filed under a clean head/sub-head, in either ledger.
- Google Sheets: GROCERY_SETUP and OTHER_EXPENSE_SETUP get column E, and every EXPENSES_YYYY / OTHER_EXPENSES_YYYY sheet gets column L, headed “Levels 4+ (path)”. They hold the path as “A › B › C”. Old rows are untouched. (v97 data is read as-is.) The character › cannot be used in a level-4+ name.
- Not yet deeper than 3 levels: recurring items, advances and the Analytics / Other filter dropdowns (they still filter on the first three levels; deeper levels show in the rows and reports).
- Apps Script: paste the new Code.gs and deploy a NEW VERSION.

## v96 — Arrange preview fits the screen
- The preview box for ARRANGE HEADS & SUB-HEADS is now short (top changes only) and its APPLY / CANCEL buttons always stay visible.

## v95 — Arrange button now refreshes the lists
- After ARRANGE HEADS & SUB-HEADS is applied, the app now clears its saved copy of the head lists and entries, so the Grocery and Other dropdowns show the new structure straight away (before, the old cached lists kept showing).

## v94 — Old grocery sub-heads removed
- ARRANGE HEADS & SUB-HEADS now also removes emptied old Grocery heads and sub-heads (Household › Rice Mil / Snacks, Vegetables, Fruits, Household, Other) from the Grocery dropdown. Anything still holding saved entries is kept. Paste the new Code.gs and deploy a NEW VERSION.

## v93 — Movie ticket, ordered lists, Groceries detail switch
- New head Entertainment › Movie ticket (applied by ARRANGE HEADS & SUB-HEADS; paste the new Code.gs and deploy a NEW VERSION).
- Analytics category filters follow the clean order.
- New GROCERIES DETAIL filter in Analytics: by default Groceries appear as one total, with one row per month in the transaction list; choose SHOW EVERY GROCERY ENTRY to see each purchase and the Breakdown under Groceries. The choice is remembered in this browser.

## v92 — Arrange heads & sub-heads
- New button on the Other tab: ARRANGE HEADS & SUB-HEADS. It shows a preview, then adds the clean heads and sub-heads (add-only, nothing deleted) and re-files old entries (e.g. Household › Snacks → Groceries › Snacks).
- Head and sub-head lists everywhere now follow the order of the clean structure.
- Salary and Bills & Recharges entries are not re-filed automatically; rename those with EDIT / RENAME so recurring items and advances follow.
- Apps Script: paste the new Code.gs and deploy a NEW VERSION.

## v91 — Clean head structure in Analytics
- Analytics rolls entries up to one clean head: Groceries, Household, Milk, Personal Care, Medical, Insurance, Vehicle, Bills & Recharges, Education, Travel, Pooja, Salary / Staff Pay. Snacks, Rice Mill, Fruits, Vegetables and Provisions all count under Groceries. Milk stays separate.
- New BREAKDOWN filter: off (one line per head), by sub-head, or by shop (Balaji, Raja Mama, Satish, Venkatesan, Market).
- Old entries are grouped by name matching at read time; nothing in Google Sheets is changed, so no Code.gs update is needed. CSV export adds Shop, For whom and Original category columns.

## v90 — Milk in analytics is monthly
- Milk day-by-day rows now appear only in the Milk tab. Advanced Analytics, its CSV export, the Intelligence panel and analytics/filtered PDFs show ONE milk row per month (litres and cost for the selected period, up to today for the current month).
- Daily-peak charts and "largest day" figures no longer include milk; milk is counted in monthly totals.
- Apps Script: paste the new Code.gs and deploy a NEW VERSION.

## v84_3_0 changes
- Recurring: each recurring item is now a compact card with an EDIT drawer (due day, pays-for month, fixed payment mode, change amount).
- Salary / "Previous month" recurring: November work is due and paid in December (labelled "November 2026"), same logic as milk. Salary categories default to this automatically; existing entries are relabelled on the next Payment Centre load.
- Fixed payment mode per recurring item: MARK PAID · CASH/UPI records the full amount in one tap. PART / SPLIT still opens the dialog.
- Pending recurring entries can be edited (EDIT AMOUNT) or removed (SKIP). Stopping a recurring item can also remove its unpaid entries.
- Sub-head / sub-sub-head fields are hidden when the category has none (no more "None").
- Mobile: the date picker opens only on a real tap, not while scrolling.
- Voice: one generic entry for every expense. Say date + last-level category name + amount + cash/UPI/credit.
- Apps Script: paste the new Code.gs and deploy a NEW VERSION of the web app. The AFV_RECURRING sheet gets two new columns (PAY MODE, PAYS FOR) automatically.

# AKASH FINEX VOICE AI (AFV AI)

**Tagline:** Speak Your Expenses. Let Intelligence Track Them.

Personal expense logging app with voice-assisted entry for milk, grocery and other expenses. Branding has been updated; the existing Google Sheets data structure and Apps Script integration are retained.

## Included files
- `index.html` — GitHub Pages frontend
- `style.css` — black/radium-green styling
- `script.js` — browser speech recognition, confirmation, filters, API calls
- `Code.gs` — Google Apps Script backend for Google Sheets
- Grocery tab — voice-first logging for Vegetables, Fruits, Groceries, Household and Other purchases
- Other Expenses tab — user-created expense heads (e.g. Travel), subheads (e.g. Ooty Trip), voice capture, verification and monthly/yearly history
- `manifest.webmanifest` and `sw.js` — installable app shell support (unique FINEX identity, see v83)
- `icon-*.png`, `favicon.ico` — app icons

## Google Sheets setup
1. Create a new Google Spreadsheet named **your existing expense-tracker spreadsheet**.
2. Open **Extensions → Apps Script**.
3. Replace the contents of `Code.gs` with the supplied `Code.gs` file and save.
4. In Apps Script, choose **Deploy → New deployment → Web app**.
5. Set **Execute as: Me** and **Who has access: Anyone**, then deploy and authorize.
6. Copy the Web app URL ending in `/exec`.
7. In `script.js`, replace `PASTE_YOUR_GOOGLE_APPS_SCRIPT_WEB_APP_URL_HERE` with that URL.

The first backend request creates a `SETTINGS` worksheet. A milk year worksheet is created automatically when the first milk entry for that year is saved. Grocery purchases are stored separately in `EXPENSES_YYYY` yearly worksheets. Custom expenses are stored in `OTHER_EXPENSES_YYYY` yearly worksheets. Expense heads and subheads are stored in `OTHER_EXPENSE_SETUP`; the app starts with example heads such as Travel, Education, Home, Medical and Shopping. Add or extend these from the Other Expenses tab. The Other Expenses tab filters entries by month and year.

## Year worksheet layout
Each year has one worksheet. Month groups are arranged horizontally with one blank column between groups:
- January A:C
- February E:G
- March I:K
- April M:O
- May Q:S
- June U:W
- July Y:AA
- August AC:AE
- September AG:AI
- October AK:AM
- November AO:AQ
- December AS:AU

Each month has Date, Litres, Amount columns, 31 daily rows, and a monthly total row. A second entry for the same date updates that date's record rather than creating a duplicate.

## GitHub Pages setup
1. Create a GitHub repository, for example `akash-finex-voice-ai`.
2. Upload `index.html`, `style.css`, and `script.js` to the repository root. `Code.gs` is kept in Apps Script, not hosted on GitHub.
3. In repository **Settings → Pages**, select deploy from the `main` branch and `/ (root)`.
4. Open the published GitHub Pages URL in Chrome on Android. Use the browser menu → **Add to Home screen** / **Install app**.

## Important notes
- Voice input uses the browser's Web Speech API. Chrome on Android is recommended; speech recognition availability depends on browser/device and internet connection. Grant microphone permission.
- English (India) and Tamil are selectable. Spoken quantities using digits (for example “1.25 litres”) and common English/Tamil number words are supported by the quantity parser. Check the recognised transcript and detected quantity before saving.
- **Milk price is set once, not entered daily.** On the Milk Voice tab, use the **CHANGE** control beside “Current milk rate” to set the price per litre and its effective date. The app saves this rate in the `SETTINGS` worksheet and automatically applies it to every milk voice entry. If the supplier changes the price, update it once with the new effective date. Older entries retain their already-saved amounts and historical rates.
- The Apps Script deployment is public so GitHub Pages can call it. Anyone who obtains the deployment URL can potentially read/write this personal spreadsheet through the exposed API. Do not store sensitive information in this spreadsheet. For stronger privacy, add authentication before using it with personal data.
- Apps Script quotas and browser speech support apply. This is a personal-use starter implementation, not a guaranteed offline voice-recognition system.

## Voice-first expense logging
- Milk: say the quantity, verify the detected litres, then save.
- Grocery: say an item and amount (e.g. “tomatoes 40 rupees”), verify the item/category/amount, then save.
- Other Expenses: create a custom head such as `Travel`, then a subhead such as `Ooty Trip`. Say an entry such as “Travel, Ooty trip, hotel booking, 2500 rupees”; the app attempts to identify the head, subhead, description and amount. Verify the fields before saving.
- Voice recognition is browser-based. Chrome on Android is recommended; always review the transcript and parsed fields before saving. The parser is best with spoken amounts in digits (for example “2500 rupees”).


## One common microphone (latest update)
The Voice Entry screen now has one shared microphone for every expense category. Speak a list such as:

`Milk. Today one and a half litre. Vegetable 500 rupees. Groceries 800 rupees. Travel Ooty 4000 rupees.`

The app creates a review card for each detected entry. Milk quantity uses the effective milk rate saved in SETTINGS. Vegetables and groceries are saved to `EXPENSES_YEAR`; travel is saved to `OTHER_EXPENSES_YEAR` under the Travel head (and the Ooty Trip subhead, created if needed). Review and edit the cards before tapping **CONFIRM & SAVE ALL**. Category-specific microphone cards are hidden; the single shared microphone is on the Voice Entry screen. Voice parsing is best-effort, so always verify the detected entries.

## v79 — Navigation, dropdowns and Payment Centre

**Upgrade steps:** paste the new `Code.gs` into Apps Script and use **Deploy → Manage deployments → Edit → New version** (keep the same `/exec` URL), then upload the new `index.html`, `style.css`, `script.js`, `sw.js`. Existing data is kept; new sheets are created on first use.

### Navigation and dropdowns
- The hamburger button sits at the top beside the AFV logo and the header stays visible while scrolling.
- The menu is an overlay on desktop and mobile alike — it never pushes the microphone or any content down. Tap outside, press Esc or choose a page to close it.
- Custom dropdowns always open inside the visible screen (upward if there is more room above), long options wrap onto several lines and no sideways scrolling is needed.

### Payment Centre (`AFV_PAYMENT_LEDGER`)
| Feature | How it works |
|---|---|
| Monthly milk bill | Daily milk entries are grouped into one obligation per month; the amount follows later edits, deletions and rate changes automatically |
| Old milk payment records | The legacy `PAYMENT_LEDGER` (one row per milk day) is migrated once into monthly records, keeping paid amounts and dates |
| Payment date | The PAY dialog records the date you actually paid (defaults to today) |
| Partial payment | Enter any amount up to the balance; the rest stays outstanding |
| Outstanding balance | Recalculated automatically (bill − paid) whenever the Payment Centre opens |
| Credit purchases | Choose **CREDIT** on a grocery/other expense (form, manual entry or voice card) to create a pending due |
| Cash purchases | **CASH** (default) creates no due |
| Recurring expenses | Entries are generated for every month from the template's start date up to the current month when the Payment Centre is opened, so missed months are caught up |
| Salary advances | Records the advance, outstanding balance and a deduction log |
| Salary deductions | Configurable monthly deduction, capped at the remaining advance (and at the salary); editable later |
| Category editing | **Other → Edit / rename / delete categories**: edit Head, Sub-head and Sub-sub-head in-app |

**Salary deductions match by name.** Use the employee's name in both places: an advance for `Servant` is deducted from a recurring obligation of type SALARY named `Servant Salary`. Create the advance **before** the salary template (or choose a first-deduction month whose salary entry has not been generated yet) — entries already generated are not rewritten.

**Category editor rules:** renaming cascades to every saved expense; deleting a category that still has saved expenses is refused; deleting never removes expenses.

## v80 — App icon, glass menu, month-end milk bills

**Upgrade steps:** paste the new `Code.gs` into Apps Script → **Deploy → Manage deployments → Edit → New version** (same `/exec` URL). Upload *all* files, including the new `icon-32.png`, `icon-180.png`, `icon-192.png`, `icon-512.png`, `icon-maskable-512.png` and `favicon.ico`, then reload the app twice (or close and reopen the installed app) so the new icon and service worker load.

- **App icon on PC:** PNG and ICO icons are now declared for the browser tab, installed app and home screen, and the AFV logo appears in the header.
- **Glass hamburger and menu:** translucent frosted-glass button and navigation panel.
- **Milk bill timing:** the monthly milk bill is created only after the month ends, dated the 1st of the next month. November's bill appears from 1 December; the running month is never billed.
- **Payment Centre month filter:** choosing a month lists that month's pending items (e.g. November's milk bill while December runs) and you can PAY them with the actual payment date. **SHOW ALL MONTHS** lists every pending item.

### v80b — themed PDF, category-based recurring & advances, month picker, install fix
- **Themed PDF:** black/radium-green banner with the AFV logo, KPI cards, spending-by-type table, striped transaction table and a lime grand-total bar. After pasting the new `Code.gs`, deploy a **New version**; if Google asks, run `authorizePdfServices` once.
- **Recurring obligations by category:** choose Main category › Subcategory › Sub-subcategory (created in **Other → Manage expense heads**), e.g. Household › Salary › Indhu, Household › TV Set Up Box. One recurring entry per category path.
- **Advances (was Salary advance):** recorded against the same category paths and deducted from the matching recurring entry each month. Advances created in v79 (by name) keep working against SALARY entries.
- **Renaming a category** updates its recurring entries and advances too.
- **Themed month picker** replaces the native month field; date pickers open on the selected date.
- **Payment Centre:** the list heading follows the chosen month, e.g. “NOVEMBER 2026 · PENDING PAYMENTS”.
- **Install:** manifest now lists PNG icons only (192, 512, maskable). All icon PNGs must be uploaded next to `index.html`.


## v83 — Payment modes, split payments, payment ledger, independent PWA identity

**Upgrade steps:** see `DEPLOYMENT_GUIDE.md`. In short: back up the spreadsheet, paste the new `Code.gs`, **Deploy → Manage deployments → Edit → New version** (same `/exec` URL), upload all files, then uninstall and reinstall FINEX.

### PWA identity
- `manifest.webmanifest` now has a unique, stable `id` (`/AKASH-FINEX-VOICE-AI-DATABASE/`). Previously `id` was `./`, which resolves to the *origin root* (`https://<user>.github.io/`) and is shared by every app on that origin — so Chrome could treat FINEX and another installed app as the same app.
- `start_url` and `scope` stay relative (`./`), so they always resolve inside the FINEX project folder.
- `sw.js` is scoped to its own folder, uses its own cache namespace (`afv-finex-ai-shell-*`), only reads/writes its own cache, and falls back to FINEX's own `index.html` offline. It never touches other apps' caches.

### Payment mode (optional everywhere)
Expense entry (manual form, grocery form, other-expense form, voice cards, edit dialog) has an optional **Payment mode**: *Not specified*, *Cash*, *UPI*, *Credit*.
| Mode | Effect |
|---|---|
| Not specified | Saved normally. No due. Never assumed to be credit. |
| Cash / UPI | Saved as paid. No due. |
| Credit | Creates a pending due in the Payment Centre. |

### Paying a due (split payments)
**MARK AS PAID** opens a dialog with one or more payment lines. Each line has its own amount, optional mode (*No mode / Cash / UPI* — Credit is not offered) and date. The outstanding balance, the amount being paid and the balance after are shown before you confirm. Example: ₹1,000 = ₹300 Cash + ₹700 UPI → two ledger rows, bill PAID. Partial payments over several dates are kept as separate rows; the bill is PAID only when the balance reaches zero.

### Data layout (existing columns never move)
- `EXPENSES_YYYY`: + `G Expense ID`, `H Payment Mode`
- `OTHER_EXPENSES_YYYY`: + `I Expense ID`, `J Payment Mode`
- `AFV_PAYMENT_LEDGER` (dues): + `K HEAD`, `L SUBHEAD`; the old `HISTORY` column is kept for reference but no longer written
- **`AFV_PAYMENT_TXNS`** (new, one row per payment, never overwritten): TXN ID, DUE ID, EXPENSE ID, TYPE, EXPENSE HEAD, SUB-HEAD, DESCRIPTION, ORIGINAL EXPENSE DATE, ORIGINAL BILL AMOUNT, PAYMENT DATE, PAYMENT AMOUNT, PAYMENT MODE, REMAINING BALANCE, PAYMENT STATUS, RECORDED AT, REQUEST KEY, SOURCE

### Safe migration (automatic, once, idempotent)
- Every existing expense gets a stable Expense ID. Rows that already had a credit due keep the key that due uses, so nothing is orphaned or duplicated.
- Existing expenses that have a due are marked **Credit**; all other historical expenses keep a **blank** mode (they are *not* assumed to be cash or paid).
- Existing payment history (old per-due JSON) is converted into individual ledger rows with their original dates and amounts; the mode is blank because it was never recorded. Paid amounts and statuses are unchanged.

### Duplicate protection
Each payment submission carries a request id. A retry (for example after a timeout) with the same id is recognised by the server and nothing is added twice. A payment can never exceed the outstanding balance.

### Edit / delete
- Deleting a credit purchase that already has payments asks for confirmation, then removes the expense, its due and its payment rows together (no orphans).
- A credit purchase with payments must stay Credit and its amount cannot go below what is already paid.

### Reports (Payment Centre → bottom)
Month or whole-year filter: cash / UPI / credit / no-mode expenses (by expense date); cash / UPI / no-mode payments against dues (by actual payment date); outstanding credit; partially paid bills; bills paid in the period split by mode; full transaction ledger. `?action=verifyPayments` on the `/exec` URL runs a read-only consistency check.


## v85 — Cash + UPI split, analytics PDF, blank month/year
See the top of `DEPLOYMENT_GUIDE.md` for deploy steps.
- **Split payment** (optional): ₹700 Cash + ₹300 UPI on any expense; stored in column K *Payment Split*. Reports count each part under its own mode.
- **Analytics → EXPORT PDF** uses the on-screen filters.
- **Blank month / year**: blank month = whole year; blank month + year = all data; month only = that month in every year.
