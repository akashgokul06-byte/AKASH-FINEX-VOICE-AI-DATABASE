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
- `manifest.webmanifest` and `sw.js` — installable app shell support
- `icon.svg` — app icon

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
