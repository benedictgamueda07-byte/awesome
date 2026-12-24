# How to duplicate the UpKidz landing page

The kit has two folders:

| Folder | What it is | Where it goes |
|---|---|---|
| `website/` | The landing page: index.html, thank-you.html, privacy.html, style.css, site.js, config.js, images/ | Netlify (a new site) |
| `apps-script/` | Code.gs + Index.html: saves the form to a Google Sheet, plus the private dashboard | Google Sheet > Extensions > Apps Script |

Before you start, decide one thing: should the copy save to the **same Google Sheet** or a **new Sheet**?

- **Same Sheet** (all registrations in one list): skip Part B. Keep `FORM_ENDPOINT` in config.js as it is.
- **New Sheet** (for example a different school or campaign): do Part B.

Tip: if you only want to see which ad a parent came from, you don't need a copy. Add `?utm_campaign=NAME` to the link in each ad. The Sheet already has a utm_campaign column.

---

## Part A: New website on Netlify

1. If you want an exact copy, `website-for-netlify.zip` in this kit is ready to upload as it is. If you changed anything (Part C), zip the **contents** of `website/`. Select all the files inside, then right-click > Compress. Don't zip the folder itself.
2. Go to https://app.netlify.com > **Add new project > Deploy manually**. Drag the zip onto the page.
3. **Project configuration > Change project name**, for example `upkidz-enroll-2`. Your link becomes `https://upkidz-enroll-2.netlify.app`.
4. Make sure the site is public:
   - Go to **Project configuration > Access & security > Visitor access**.
   - Password protection should be **off**.
   - Open the link in a private window. It should open without a login.
5. To update later: in the project's **Deploys** page, drag a new zip onto the "drag and drop" box.

## Part B: New Google Sheet + script (only for a new Sheet)

1. Create a new Google Sheet. Leave the first tab empty; the script adds the headings.
2. **Extensions > Apps Script**.
3. Paste the script:
   - Delete everything in `Code.gs` and paste all of `apps-script/Code.gs`.
   - Click **+ > HTML** and name it exactly `Index`. Paste all of `apps-script/Index.html`.
4. In Code.gs, change these lines at the top:
   - `DASHBOARD_KEY = 'CHANGE-ME'`: your own secret, at least 12 characters, no spaces (e.g. `upkidz-7Kq29-mangga-Rt84`). Never post it anywhere.
   - `PROMO_DEADLINE`: the promo's last day. The month counts from 0, so `new Date(2026, 11, 31…)` = Dec 31.
   - `BRANCHES`: the branch names. They must match the form exactly.
5. Save. Deploy:
   - **Deploy > New deployment > type: Web app**.
   - Set **Execute as: Me** and **Who has access: Anyone**.
   - Click **Deploy** and allow access. (Google may warn "unsafe": click Advanced > Go to project.)
6. Copy the **Web app URL** (ends in `/exec`). It goes into config.js as `FORM_ENDPOINT`.
7. Dashboard link: the same URL + `?key=YOUR-SECRET`. Bookmark it. Anyone with that full link can see the registrations, so don't share it.
8. When you change Code.gs later: **Deploy > Manage deployments > pencil > Version: New version > Deploy**. The URL stays the same.

Don't press **Run** in the editor. It shows an error because there's no form being sent. That's normal.

## Part C: What to change in the website files

### config.js (settings)
| Setting | What to put |
|---|---|
| `FORM_ENDPOINT` | The /exec URL from Part B (or keep the current one for the same Sheet) |
| `PIXEL_ID` | Meta Pixel ID from Events Manager, or `""` |
| `MESSENGER_URL` | One main Messenger link, or `""` to show the "Choose your branch" list |
| `BRANCH_MESSENGER` | Each branch's `https://m.me/...` link (for a profile.php?id=123 page: `https://m.me/123`) |
| `BRANCH_PAGES` | Each branch's Facebook page link |
| `PROMO_DEADLINE` | Last promo day, `YYYY-MM-DD`. After this date the page switches by itself. |
| `SHOW_SAMPLE_NOTICE` | `false` when live |

If you add or remove a branch, also change:
- the `<select name="branch">` list in index.html;
- the town list for the auto-pick (search index.html for `alaminos`);
- `BRANCHES` in Code.gs.

### index.html (page text)
- Promo text has two versions: `class="p-on"` (during the promo) and `class="p-off"` (after). Edit both.
- Prices: search for `15,700`, `18,700`, `21,700`, `24,700`, `5,700`, `9,700`, `3,000`. Change every match, in thank-you.html too.
- Installment schedules: in the "Reserve" section's price cards (both p-on and p-off).
- Testimonials: the top carousel (search `hqTrack`) and the middle section. Use real ones only, with the parent's permission.
- Photos: replace files in `images/` with the same names (class-1.jpg, class-2.jpg, class-3.jpg, child.jpg). About 1200px wide, JPG.

### thank-you.html
- The amounts on the payment buttons and the notes, near the bottom script (`resAmt`, `tOn`, `pOn`, `tOver`, `pOver`).

### privacy.html
- Change the school name or contact line if the copy is for a different school.

## Part D: Test before you run ads

1. Open the new link and check `?promo=on` and `?promo=over` at the end of the URL. Both price versions should show.
2. Fill in the form with a test name and press **Reserve a Slot**.
   - You should land on the thank-you page.
   - A new row should appear in the Sheet.
3. On the thank-you page, tap a pay button. The right branch's Messenger should open with the message typed in.
4. Open the dashboard link (`/exec?key=YOUR-SECRET`). The test row should be there. Delete it afterwards.
5. Put the new Netlify link in your Facebook ads.
