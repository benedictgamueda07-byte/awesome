# UpKidz Enrollment System — Google Apps Script web app

A browser version of the UpKidz Enrollment System. The UI is a dashboard in the style of the
"Edusync" reference, in UpKidz orange and teal, with the UpKidz logo. The data lives in a
**Google Sheet**, so there are no macros to enable, it works on phones, and **one sheet holds every
year** (no End of Year / Beginning of Year copy-paste).

The whole project is **two files**:

| File | Put it in Apps Script as |
|---|---|
| `Code.gs` | Script file **Code.gs** (server: database, saving, validation, import) |
| `Index.html` | HTML file **Index** (the whole web page: design, all pages, charts, and the embedded UpKidz logo) |
| `appsscript.json` | Project manifest (optional, see step 4) |

## Pages
- **Month picker:** Dashboard, Students, Monthly Records and Performance share one month. Change it on any
  of those pages and the others follow (the year is the selector at the top right).
- **Dashboard:** active students, new enrollments, equivalent sales, total dues; students per program;
  sales and dues for the last 8 months; enrollment flow; recent enrollments; program performance; top
  packages; calendar; **renewals due** (one-click Re-enroll); recent activity. Click **New Enrollments** for the
  list of new and re-enrolled students whose package starts that month; click **Recent Enrollments** for
  everything registered in the last 30 days. **Top Packages** = the 5 packages with the most students attending
  that month, with their equivalent sales per month. Owners and co-owners also see when each enrollment was
  registered and last edited (in these lists and in the student profile).
- **Add Student:** program, package, name (capitalised automatically), start month and year (suggested from
  the last student added; the year can be last year, this year or next year), and discount. The live summary shows duration, fee, net price and per month, and
  flags returning students and packages that continue into next year. While typing a name, students already
  in the system are suggested (pick one with the mouse or arrow keys + Enter) so re-enrollments need no retyping.
- **Students:** search, filters, and **Sort by** (top right): name, first month enrolled, last month attended,
  total spent, or total enrollments; the arrow button flips the order. A profile shows each student's history, with **Edit / Drop**, **Cancel**
  and **Re-enroll**. The owner and co-owners also see **Delete student** (removes the student and all their
  enrollments; a copy goes to the spreadsheet's **Deleted** sheet).
- **Monthly Records:** the three program tables for any month (sorted by package length, then name), with
  totals, royalty, marketing, total dues, retention and drops. Includes **Print**.
  - **Dues & Payments:** every month's total dues with **✓ Paid** (blank until verified), the date paid, the reference or
    note, and who verified it.
  - **Only the owner can verify a payment:** click *Mark as paid*, enter the date and reference, then
    *Verify as paid*. You can edit it or remove the Paid status later.
  - The branch admin sees the status (also on the Dashboard Total Dues card) but cannot change it.
  - **Mark all as paid** (owner): marks every unpaid month of the year up to this month in one step, with one date and
    reference. Future months are not included.
  - **A paid month is frozen** at the amount verified. Editing its date or reference keeps that amount; remove "Paid" first
    to verify it again with a new amount.
  - **Late joiners:** a student added *after* a month was paid who still attends that month (e.g. the term starts in
    November, November is paid on Dec 5, the student is added on Dec 10 with a November start) does not change the paid
    month. Their RF & MC for that month is added to the next unpaid month (December), which shows the note
    "RF & MC for late joiner: Name ₱amount (Nov 2026)". The note is saved with that month's payment.
  - If other records change after verification (edits, drops), the table flags "changed since verified"; the verified
    amount is kept.
  - Payments are stored in the **Dues** sheet.
- **Performance:** **HEALTHY / NEEDS ATTENTION** for the month, and KPIs grouped by category:
  - **Students:** active students, new students, drop rate.
  - **Retention:** retention rate, renewal rate, repeat student rate.
  - **Revenue:** equivalent sales (growth), average revenue per student, **average package value**, and
    lifetime value.

  Then a trend grouped the same way, and 2 charts. The trend can show any year since opening, or
  **Lifetime** (every month since the first enrollment, with totals and averages).
- **Settings** *(only you, the account that deployed the app, can see or change these)*: branch name
  (shown under the logo), admin
  name, royalty and marketing rates, KPI targets, the price list, **People & roles** (co-owners and admins by email), and **Upload data**. To let another account manage
  Settings, add its email to `SETTINGS_EDITORS` at the top of Code.gs.

## People & roles (Settings → People & roles)
Only the owner and co-owners see this section. Add, remove or change people any time, then **Save changes**.

| Role | Can do |
|---|---|
| **Owner** (you: the account that ran *setup* / owns the database spreadsheet) | Everything. Always has access and can't be removed |
| **Co-owner** | Same as the owner: Settings, verify dues, upload data, manage people (a co-owner can't remove their own co-owner role) |
| **Admin** | Add students, edit, drop, re-enroll, every page except Settings |

- Once at least one person is listed, **only the owner and the listed people** can open the app; anyone else sees a
  "No access" screen. With an empty list, anyone who can open the link can use it.
- The list is saved in the script's properties, not in the spreadsheet, and only the owner and co-owners receive it.

**Important: Google only tells the app who is visiting in some setups.**
| Admins use… | Deploy the web app as | Tick "Share the database spreadsheet"? |
|---|---|---|
| Accounts in **your Google Workspace** (e.g. `@upkidz.ph`) | Execute as **Me**, access **Anyone within your domain** | No |
| **Personal Gmail** accounts | Execute as **User accessing the web app**, access **Anyone with a Google account** | **Yes**: the app then runs as each admin, so they need edit access to the spreadsheet |

With personal Gmail and "Execute as: Me", Google hides the visitor's email, so the app can't match it to the
list and admins would be locked out. In the Gmail setup, admins can also open the spreadsheet itself, so keep
the script **standalone** (created at script.google.com, not from Extensions → Apps Script in the sheet), so
that sheet editors can't see or change the code. Removing an admin also removes the spreadsheet access the app gave.

## Setup (about 10 minutes)
1. Create a new **Google Sheet** (e.g. "UpKidz Enrollment – Malasiqui").
2. In the sheet: **Extensions → Apps Script**.
3. Add the two files:
   - Replace the contents of **Code.gs** with this `Code.gs`.
   - Click **＋ → HTML**, name it **Index** (Apps Script adds ".html"), and paste all of `Index.html`.
     It is long because the logo is embedded in it, so make sure you paste everything.
4. *(Optional)* **Project Settings → Show "appsscript.json"**, then paste `appsscript.json`. This sets the
   Manila time zone and makes the web app private to you by default.
5. Save. Choose the function **setup** in the toolbar, click **Run**, and allow the permissions.
   This creates the sheets **Enrollments, Settings, Dues, Import**.
   - Check **Settings**: branch name, rates, targets, programs (with Section) and the price list.
   - **Replace all** (Settings → Upload data): when uploading a corrected file for the same branch, tick "Replace all … enrollments
     currently in the system". The current records are copied to the "Deleted" sheet and replaced by the file, so nothing is doubled.
     If the file imports nothing, the existing records are kept. Payment statuses are not touched.
   - **Update price** (Settings → Programs & price list, owner / co-owner): enter the new fee and the month it takes effect.
     Enrollments that start in that month or later get the new fee; enrollments already saved keep theirs. Every price is kept
     in the Settings sheet (column L "Effective From", blank = original price), and the price history can be viewed or a
     scheduled price removed from the same window.
   - **Old rate is not a discount**: when a student paid an earlier price that is in the package's price history (e.g. ₱12,000 before the ₱24,000 price), the app shows that earlier price as the fee and no discount. Only money taken off that price shows as a discount. Sales and dues use the amount paid either way.
   - **Same One-on-One packages everywhere**: every One-on-One Tutoring program uses `ONE_ON_ONE_PACKAGES` in Code.gs (2x: 1, 3, 10 months; 4x: 1, 2 months). This is applied automatically the first time the app opens after the update (and again whenever `ONE_ON_ONE_PACKAGES` changes, or if a One-on-One program has no packages). You can also run `standardizeOneOnOne` from the editor. It replaces only the One-on-One rows of the price list and renames old package names on existing enrollments (`1 Month` → `1 Month (2x)`, `Summer 2 Months` → `2 Months (4x)`, …). Run it again after any upload that brings back the old names.
6. **Deploy → New deployment → ⚙ Web app.**
   - *Execute as:* **Me**.
   - *Who has access:* **Only myself**, or **Anyone within [your Google Workspace]** if staff should use
     it. Avoid "Anyone": the data is about children.
   - Click **Deploy** and open the **Web app URL**. Bookmark it, or add it to a phone's home screen.
7. After you change the code: **Deploy → Manage deployments → Edit → Version: New version → Deploy**.
   The URL stays the same.

Back in the spreadsheet, the **UpKidz** menu (after reloading the sheet) has *Set up / repair sheets*,
*Import rows from the Import sheet*, and *Load sample data* (fictional names, only into an empty sheet).

### Which spreadsheet does it use?
1. The spreadsheet the script is attached to (if you opened Apps Script from **Extensions** in a Sheet).
2. Otherwise the one it used before.
3. Otherwise it **creates "UpKidz Enrollment Database"** in your Google Drive automatically.

Run **showDatabaseUrl** in the editor to see which one is in use. To force a specific spreadsheet, paste
its ID (the long code in its URL) into `var SPREADSHEET_ID = '';` near the top of Code.gs.

## Bringing in your data
### From the website (easiest)
1. Open the web app → **Settings** (only the owner sees it) → **Upload data** → **Choose file…**
2. Pick an **Excel (.xlsx)**, **CSV** or **JSON** file. The app finds the sheet with an *Enrollment ID* /
   *Full Name* header row (e.g. the **Import** sheet of a branch import file, or the Excel system's
   **Enrollment History**).
3. A preview shows how many rows are **new** and how many are **already in the system** (skipped).
   If the file also has **Programs** and **Price List** sheets, tick the box to replace them in Settings.
4. Click **Import**. Uploading the same file again adds nothing.

JSON format: `{"programs":[{"Program":…,"Section":…,"Short label":…}], "priceList":[{"Program":…,"Package":…,"Months":…,"Program Fee":…}], "enrollments":[{"Enrollment ID":…,"Full Name":…,"Program":…,"Package":…,"Start Month":…,"Start Year":…, …}]}`
(the same column names as the Enrollments sheet; a plain array of enrollments also works).

### Through the spreadsheet
1. In the Excel file, select the **Enrollment History** table *including its header row*, and copy it.
2. In the Google Sheet, open **Import**, click **A3**, and paste.
   - Do the same afterwards for **Previous Years** if you have it: clear the Import rows first, then paste
     at A3 again.
3. Menu **UpKidz → Import rows from the Import sheet**. Rows already in the system are skipped, so
   carried-over copies of the same enrollment are counted once.

Columns are matched by header name, so the Excel layout works as-is. Every year can go into the same
sheet: the app works out which months each package covers from Start Month/Year and the package length.

## How the numbers are calculated
Same rules as the Excel system:
- Per month = net price ÷ package months.
- Equivalent sales = Σ per month of the students active that month.
- Royalty and marketing use the Settings rates; total dues = royalty + marketing.
- Retention = students also enrolled last month ÷ last month's students.
- Renewal = packages that ended (not dropped) whose student enrolled again later.
- LTV = total paid ÷ students.
- Average package value = equivalent sales ÷ (active students + new students + re-enrolled students) for the month.

## Tests
`tests/` runs the real `Code.gs` against an in-memory spreadsheet:
- `node tests/test-code.js` runs 79 checks: enrollment, re-enrollment, duplicates, validation, drops, price
  kept on edit, cancel, owner-only settings / dues / upload / people & roles, and import de-duplication.
- `node tests/build-preview.js sample <path-to-chart.umd.js>` builds `preview.html`, a fully working copy of
  the web app (with fictional sample data) that you can open in a browser.
