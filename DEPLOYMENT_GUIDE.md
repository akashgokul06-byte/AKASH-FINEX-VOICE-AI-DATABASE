# v88 — Lock-timeout fix, icon buttons, remove stray credit entries

**New in v88**
1. **No more "Lock timeout" / "did not respond within 35 seconds".** The Payment Centre used to lock the whole spreadsheet and rewrite the ledger every time it was opened. Now that housekeeping runs at most once every 30 seconds, is skipped (not failed) if another save is running, and only changes rows that actually changed. Every save clears the 30-second gap, so new data is still picked up. The app now waits 60 s (was 35 s) and shows a plain message if Sheets is busy.
2. **Recurring cards redesigned.** Pencil = edit settings / change amount. Rupee-with-back-arrow = amount change history (the number is how many changes). STOP / RESUME stays as a text button. An old CSS rule was spreading each card into side-by-side columns; fixed. The same pencil / skip icons are used on pending rows.
3. **Remove a wrong credit entry.** Pending rows that came from the Grocery or Other tab now have a trash icon. It deletes the pending bill and the expense record behind it (after a confirmation). Part-paid bills are refused.

**About the extra "SALARY · VIJAYA ₹500" (type OTHER):** recurring salary shows as type RECURRING. A row of type OTHER is a credit purchase saved from the Other tab or a voice card (Head Salary › Sub-head Vijaya, 01-12-2026, Credit). The app never creates one by itself. A save that showed a timeout on screen can still finish on the server, which is a likely way it got there. Use the trash icon on it.

**Deploy order**
1. Apps Script → replace all of `Code.gs` with the v88 file → Save.
2. Deploy → Manage deployments → pencil → Version: **New version** → Deploy (same `/exec` URL).
3. Upload `index.html`, `script.js`, `style.css`, `sw.js` to GitHub, commit. Open the app, press Ctrl+F5 once.

**Tested:** new backend functions against a mock sheet (milk sync idempotent, maintenance gate skips the lock, remove action, part-paid refusal) and the UI in headless Chromium (desktop + 390 px). **Not tested** on your live Google Sheet.

---

# v85 — Cash + UPI split, analytics PDF, blank month/year filters

**New in v85**
1. **Split payment on every expense** (manual form, Grocery, Other, and the edit dialog): under *Payment mode* tap **＋ SPLIT BETWEEN CASH & UPI (OPTIONAL)** and enter e.g. Cash 700 + UPI 300. The whole payment selection stays optional; you can also fill only one part (the rest is shown as "not specified"). Cash + UPI can never exceed the amount, and a split cannot be combined with Credit. Choosing a normal mode closes the split.
2. **PDF from Advanced Analytics**: new **EXPORT PDF** button (also in *12 · Reports centre*). It applies exactly the filters on the screen (period, type, categories, min/max, search).
3. **Blank month / blank year** in both *PDF reports* and *Advanced Analytics* (Analysis period = "Month / Year"):
   | Month | Year | Result |
   |---|---|---|
   | blank | chosen | whole year |
   | blank | blank | all available data (with the other filters) |
   | chosen | blank | that month from every year that has data |
   | chosen | chosen | that month |

**Data safety:** nothing is moved. `EXPENSES_YYYY` and `OTHER_EXPENSES_YYYY` get one new column at the end, **K = Payment Split** (added automatically on first read). Old rows stay blank there. A split expense stores mode `SPLIT` in the mode column and `{"CASH":700,"UPI":300}` in column K. A split that equals the full amount in one mode is stored as plain CASH/UPI.

**Deploy order**
1. Apps Script → replace all of `Code.gs` with the v85 file → Save.
2. Deploy → Manage deployments → pencil → Version: **New version** → Deploy (same `/exec` URL).
3. If Google asks for permission, run `authorizePdfServices` once.
4. Upload `index.html`, `script.js`, `style.css`, `sw.js` to GitHub, commit. Open the app and press Ctrl+F5 once. No reinstall needed.

**Notes**
- Very large PDFs (more than 600 records, e.g. all data) show *month* and *category summaries* instead of every transaction, because Google Docs builds big tables very slowly. Narrow the filters to get a full transaction list.
- "All data" PDFs read every year sheet and can take up to about a minute; the app waits up to ~3 minutes.
- Voice cards still use the single payment-mode dropdown (no split). Say the amount, then edit the saved entry to add a split if needed.
- Not tested on your live Google Sheet; tested against a mock backend in headless Chromium (split save, over-allocation guard, all four period combinations, PDF requests).

---

# v84 — Grocery heads (what changed, how to deploy)

**New in v84:** the Grocery tab now has Head → Sub-head → Sub-sub-head (for example *Raja Mama Shop › Vegetables › Monthly bill*), with add / rename / delete under **Manage grocery heads**. Item / description is optional. Renaming a head updates every saved grocery expense and any credit due that mentions it. A head that still has saved expenses cannot be deleted (rename it instead).

**Data safety:** nothing is moved or rewritten. A new `GROCERY_SETUP` sheet is created on first use and seeded with Vegetables, Fruits, Groceries, Household, Other plus any category already found in your `EXPENSES_YYYY` sheets. `EXPENSES_YYYY` gets two new columns at the end (I = Sub-category, J = Sub-subcategory); old rows stay blank there.

**Deploy order (same as before):**
1. Apps Script → replace all of `Code.gs` with the v84 file → Save.
2. Deploy → Manage deployments → pencil icon → Version: **New version** → Deploy (the `/exec` URL stays the same).
3. Upload `index.html`, `script.js`, `style.css`, `sw.js` (and the other files) to the GitHub repository, commit.
4. Open the app, press Ctrl+F5 once. No reinstall is needed for v84 (the app identity is unchanged from v83).

---

# AFV FINEX v83 — Deployment & reinstall guide

> I could not push to GitHub or open your live Google Sheet from here. Everything below is for you to apply.
> Local test results are in "What was and was not tested" at the end.

## 0. Why FINEX opened DriveLog (most likely cause)
The old manifest had `"id": "./"`. A manifest `id` is resolved against the **origin**, not the folder, so it became
`https://<your-user>.github.io/` — the same identity for every app hosted on that GitHub Pages origin.
Chrome identifies an installed app by this id, so when you installed FINEX it matched the already-installed app on the same origin and launched that one.
New `id`: `/AKASH-FINEX-VOICE-AI-DATABASE/`. (It only needs to be unique and stable; it doesn't have to match the real URL.)
I could not see DriveLog's manifest. If DriveLog also uses `"id": "./"`, FINEX's new id still makes FINEX distinct; DriveLog is not touched.

## 1. Back up the spreadsheet (2 minutes)
Google Sheets → **File → Make a copy**. The upgrade only adds columns/sheets, but keep a copy.

## 2. Deploy the Apps Script backend
1. Open the spreadsheet → **Extensions → Apps Script**.
2. Select all of `Code.gs`, delete, paste the new `Code.gs`, **Save**.
3. **Deploy → Manage deployments → ✎ (Edit) on the existing deployment → Version: New version → Deploy.**
   Keep the same deployment so the `/exec` URL — already in `script.js` — does not change.
4. Open `YOUR_EXEC_URL?action=verifyPayments` in a browser tab. First run triggers the one-time migration. You should see
   `{"ok":true,...,"message":"All payments are consistent."}`.
   If Google asks to authorise, approve (same account as before).
5. Open the app, then visit **Grocery**, **Other**, and **Payment centre** once (this upgrades each year's expense sheet the first time it is read). In the spreadsheet confirm: new sheet **AFV_PAYMENT_TXNS**; `EXPENSES_YYYY` has Expense ID + Payment Mode in G:H; `OTHER_EXPENSES_YYYY` in I:J.
   Old rows with a credit due now say CREDIT; other old rows have a blank mode — expected. Repeat for each older year you want to browse (it happens automatically when you open that month).

## 3. Publish the front end (GitHub)
Replace these files in the FINEX repository root with the supplied ones, then commit:
`index.html`, `script.js`, `style.css`, `Code.gs` (kept for reference), `manifest.webmanifest`, `sw.js`, `README.md`
(icons are unchanged). Via web: **Add file → Upload files** → commit to `main`. Via git:
```
git add index.html script.js style.css Code.gs manifest.webmanifest sw.js README.md DEPLOYMENT_GUIDE.md
git commit -m "v83: payment modes, split payments, payment ledger, independent PWA identity"
git push
```
Wait ~1–2 minutes for GitHub Pages, then open the FINEX URL in a Chrome tab and press **Ctrl+Shift+R**.
Do not edit or redeploy the DriveLog repository.

## 4. Reinstall FINEX on Windows 7 / Chrome 109 (do this once)
The old install is registered under the old id, so it must be removed first. **Be careful to remove only FINEX.**
1. Close the FINEX/DriveLog windows.
2. Chrome → address bar `chrome://apps` → right-click **AKASH FINEX VOICE AI** (AFV icon) → **Remove from Chrome**. Do not touch DriveLog.
3. Unpin/delete the old FINEX taskbar/desktop/Start-menu shortcut.
4. Do **not** use "Clear all site data" for github.io — DriveLog shares that origin and would lose its data.
   Instead, with the FINEX page open press **F12 → Application → Service Workers**, find the entry whose scope ends in `/AKASH-FINEX-VOICE-AI-DATABASE/` → **Unregister**.
5. Open the FINEX page in a normal Chrome tab → **Ctrl+Shift+R**.
6. Chrome menu ⋮ → **Install AKASH FINEX VOICE AI…** (or the install icon at the right end of the address bar). Confirm.
   Use *Install*, not "Create shortcut".
7. Pin the new window's taskbar icon. Window title should read **AKASH FINEX VOICE AI**, icon = AFV logo.
8. Verify identity: in the FINEX tab F12 → Application → **Manifest** → *Identity → id* shows `…github.io/AKASH-FINEX-VOICE-AI-DATABASE/`.
   Open DriveLog from its own shortcut — it should still open DriveLog, and FINEX from its shortcut should open FINEX.
   `chrome://apps` should list two separate apps.

## 5. Live test checklist (about 10 minutes — please run these; I have not run them on your live site)
1. Grocery → ₹500, mode **Cash** → saved; Payment Centre shows no new due.
2. ₹500 **UPI** → no due.
3. ₹1,000 **Credit** → one pending due.
4. Expense with **Not specified** → saved, no due.
5. MARK AS PAID on the ₹1,000 due → payment 1 ₹300 Cash, **+ ADD ANOTHER PAYMENT** → ₹700 UPI → RECORD 2 PAYMENTS → bill disappears from pending; Payment-mode report shows Cash ₹300 / UPI ₹700.
6. ₹5,000 credit; pay ₹1,000 UPI (5th), ₹1,500 Cash (10th), ₹500 UPI (15th) → PARTIAL, outstanding ₹2,000; later pay ₹2,000 (any/no mode) → PAID. Ledger lists 4 rows with their dates.
7. Reports → month filter; confirm cash/UPI totals use the payment date.
8. Open `…/exec?action=verifyPayments` → "All payments are consistent."
9. Open an old month's expenses → history intact; old credit dues still show their balances.

## 6. Behaviour decisions to be aware of
- Old expenses with no due keep a **blank** mode (not assumed cash/paid) — they show in reports as "No mode recorded".
- Old payment history is migrated as ledger rows with **blank mode** (the mode was never recorded) and original dates/amounts.
- Cash/UPI/blank expenses never appear in the Payment Centre (no due). Their totals are in the Payment-mode report by expense date.
- Milk bills and recurring bills are also dues, so their payments (with mode) appear in the "payments against dues" figures.
- Deleting a credit expense that has payments needs a confirmation and removes its due + payment rows together.
- A payment-mode change from Credit to something else is refused once payments exist.
- Payment rows store the *balance after that payment* as it was when recorded; they are never rewritten.
- Chrome 109 note: app code avoids features newer than Chrome 109. (Chrome 109 is the last Chrome release for Windows 7, so no browser update will be offered.)

## 7. What was and was not tested
Tested here (not on your live site): the full `Code.gs` ran against an in-memory Google-Sheets simulator with a legacy-format database — 70 checks, all pass (legacy migration, cash/UPI/credit/blank, ₹300+₹700 split, ₹5,000 in three instalments + final, retry de-duplication, over-payment and Credit-as-settlement refusals, monthly/yearly report by payment date, edit/delete without orphans, consistency check). The real front end was driven in headless Chromium (desktop + 390 px mobile) against that backend — all pass, no console errors.
**Not tested:** real Google Sheets / Apps Script, GitHub Pages, Windows 7, Chrome 109 itself, installation and launch behaviour of the PWA, your DriveLog app. Those are covered by sections 2–5.
