# UpKidz enrollment landing page

A one-page enrollment site for Facebook ads: Toddler and Preschool PlayTrack, the Early Enrollment Promo (₱3,000 off until Dec 31), real parent testimonials, a registration form and an online payment step.

## Files

| File | What it is | Edit it? |
|---|---|---|
| `index.html` | The landing page | Yes, for text changes |
| `config.js` | Settings: Pixel, form, Messenger, payment links | **Yes, start here** |
| `thank-you.html` | Payment page shown after the form; tells Facebook "Lead" | Rarely |
| `privacy.html` | Privacy policy (Facebook requires one) | Have it checked |
| `style.css` | Colours and layout (brand colours at the top) | Rarely |
| `site.js` | Form, Pixel and Messenger code | No |
| `google-sheet-script.gs` | Sends registrations to a Google Sheet | Copy into Google |
| `images/` | Put `hero.jpg` (real class photo) here | Yes |

## Set-up, step by step

1. **Hero photo.** Save a real, bright class photo (landscape, about 1600 px wide, under 400 KB) as `images/hero.jpg`. It replaces the illustration automatically. Get written parent consent for any child shown.
2. **Registrations to Google Sheets.** Follow the steps at the top of `google-sheet-script.gs`, then paste the Web app URL into `FORM_ENDPOINT` in `config.js`.
3. **Payment by Messenger.** The "Pay ₱5,700 now" / "Pay in full" buttons open the Messenger of the branch the parent chose, with a message already typed (child, program and how they want to pay). Your team replies with GCash, Maya or bank details.
4. **Messenger links.** Put each branch page's `https://m.me/...` link in `BRANCH_MESSENGER`, and your main page's link in `MESSENGER_URL` (used by the "Message us" buttons on the landing page).
5. **Branches.** Put a link to your branch list (Facebook post or Google Maps list) in `BRANCHES_URL`.
6. **Meta Pixel.** Copy your Pixel ID from Events Manager into `PIXEL_ID`. The page sends PageView, InitiateCheckout (form started), Lead (reached the payment page) and Contact (Messenger click).
7. **Go live.** Drag this whole folder onto https://app.netlify.com/drop (free). You get a link straight away, and you can connect your own domain later. Set `SHOW_SAMPLE_NOTICE` to `false` first.
8. **Test.** On your phone: open the page, submit the form, check the new row in the Sheet, open each payment link.

## Facebook ad links

- Toddler ads: `https://YOUR-SITE/?utm_source=facebook&utm_campaign=toddler-earlybird`
- Preschool ads: `https://YOUR-SITE/?program=preschool&utm_source=facebook&utm_campaign=preschool-earlybird`

`?program=preschool` pre-selects Preschool in the form. The `utm_` values are saved with each registration, so you can see which ad brought each parent.

## Before publishing: still to confirm

- [ ] Official names: "Toddler PlayTrack" / "Preschool PlayTrack", or "Toddler's Playgroup" / "Preschool Development Program"
- [ ] Preschool: age cut-off, group size, session length, fee, and whether the early bird applies
- [ ] Inclusions, schedules and registration requirements
- [ ] FAQ answers: parents/yayas in class, missed sessions, potty training, refunds
- [ ] Permission from each parent whose words are used (Jessy's, Jace's, Zion's, Liam's, Gio's, Bryson's, Sofia Brielle's, Stark's, Ayesha's and Marco's parents)
- [ ] Real UpKidz logo file and class photos
- [ ] Privacy policy checked

## Registrations dashboard
`google-sheet-script.gs` + `admin-dashboard/Index.html` go into ONE Apps Script inside the registrations Sheet. The form posts to the web-app link; the private dashboard is the same link + `?key=YOUR_SECRET` (set `DASHBOARD_KEY` in the script). Keep that link private.
