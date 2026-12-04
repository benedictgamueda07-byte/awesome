# HiFive English – Teacher Recruitment Website

A one-page hiring site for home-based ESL teachers. Plain HTML/CSS/JS: no build step, free to host.

## Files
| File | What it is |
|---|---|
| `index.html` | The landing page (all text lives here) |
| `styles.css` | Colours and layout (poster colours are at the top) |
| `script.js` | **Settings**: your Google Form link and email |
| `privacy.html` | Privacy notice (Philippine Data Privacy Act) |
| `assets/` | Logo and teacher photo |

## 1. Connect your Google Form
Open `script.js` and paste your form link:
```js
const APPLY_URL = "https://forms.gle/your-form-id";
```
Until you do, every **Apply Now** button opens an email to hifive.english@outlook.com.

## 2. Check the text
Search `index.html` for `EDIT:` and confirm:
- Pay details (pay basis, class length, payday, payout method)
- Class schedule (the "A day as a HiFive teacher" times)
- The sample video (placeholder for now)
- FAQ answers

## 3. Put it online for free (Netlify Drop, about 2 minutes)
1. Go to https://app.netlify.com/drop and sign up (free).
2. Drag the whole `hifive-site` folder onto the page.
3. You get a link like `hifive-english.netlify.app` (rename it in Site settings).
4. To update later, drag the folder again under **Deploys**.

Cloudflare Pages also works and is free.
