# UpKidz PlayTrack: Progress Reports website

A simple website for writing the monthly Toddlers PlayTrack progress report around the 6 Stations of PlayTrack.

## How to open it
- **Easiest:** double-click `dist/PlayTrack-Progress-Reports.html`. It works offline in Chrome or Edge.
- Or open `index.html` with `app.js`, `app.css`, and `logo.js` kept in the same folder.

## Workflow
1. **Children:** add each child once (full name, nickname, pronoun, birthdate, package dates, photo).
2. **Themes:** add the report month, then each weekly theme with:
   - its **goal**
   - **what we prepared** for each of the 6 stations
   - **Try at Home** activities
3. **Observe:** after each session, for every child:
   - tap a level 1–4 per station and write a short note
   - add quick-tap observations (arrival, mood, behaviour, play, self-help, firsts), the child's own words, and notes
   - mark absent children
4. **Reports:**
   - **Generate draft:** levels are calculated from observations, and Strengths and Comments are drafted from teacher notes only.
   - The teacher edits the draft and reviews the **Checks** (pronouns, missing observations, text copied from other reports or last month).
   - Click **Teacher checked**, then **Approve**, then **Print / Save PDF**.
5. **Design:** customize the report's colors, logo, font, text size, section names, what to show or hide, and the signatures.

## The 6 Stations
Focus & Independence · Social Confidence · Communication and Language · Curiosity and Discovery · Body & Movement · Thinking and Problem Solving

Levels: 1 Beginning · 2 Emerging · 3 Developing · 4 Confident

## Data
- All data is stored **in the browser on this computer** (localStorage). Nothing is uploaded.
- Use **Data & Settings → Export backup** regularly, and **Import** to move data to another computer.
- To let all teachers share the same data from different devices, the next step is to add an online database with logins.
