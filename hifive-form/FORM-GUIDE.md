# HiFive English: Google Form Setup Guide

Sign in to Google as **esl.hifive@gmail.com** before you start.

There are two ways to build the form:
- **Option A (faster, about 10 minutes):** run `create-form.gs`. It builds everything except the two upload questions.
- **Option B (by hand, about 40 minutes):** copy the questions below into a new form at forms.google.com.

Either way, you must **add the two upload questions by hand** (Section 5). Google doesn't let scripts create upload questions.

---

## Option A: Run the script
1. Go to **script.google.com** and click **New project**.
2. Delete the sample code, paste all of `create-form.gs`, and click **Save** 💾.
3. Click **Run** ▶. Google will ask for permission: click *Review permissions*, choose your account, then *Advanced* → *Go to project* → *Allow*. (The warning appears because you wrote the script yourself; it's safe.)
4. Open **Execution log** at the bottom. It shows 3 links:
   - **EDIT link:** open it and do the Section 5 upload questions below
   - **LINK for the website:** send this to me (it goes into `script.js` as `APPLY_URL`)
   - **Applicants sheet:** your review list
5. Do **Section 5** and **Final settings** below.

---

## The questions (for Option B, or to check Option A)

`*` = required. Turn on **Required** for these.

### Form title and description
**Title:** HiFive English – Home-Based ESL Teacher Application

**Description:**
> Thank you for your interest in teaching with HiFive English! 🖐️
> We teach English online to kids aged 5–7 in China. This application takes about 10 minutes.
> Please prepare your CV and a 1–2 minute video introduction.
> Applying is 100% FREE. We will never ask you for payment.

### Section 1: Quick check
| Question | Type | Answers |
|---|---|---|
| Quick check: Do you have ALL of the following?* | Multiple choice | Yes, I have all of them / Not yet |

**Description of the question:** ✔ Laptop or desktop with a webcam ✔ Headset with a microphone ✔ Stable internet (10 Mbps or faster) ✔ Quiet, well-lit place to teach ✔ Available on weekday evenings and/or weekends

**Branching:** click ⋮ → *Go to section based on answer*. "Yes" → *Continue to next section*. "Not yet" → the **"Thank you for your interest"** section (the last one).

### Section 2: About you
| Question | Type | Notes |
|---|---|---|
| Full name* | Short answer | |
| Mobile number* | Short answer | Help text: "Example: 09171234567" |
| Facebook profile link or Messenger name | Short answer | Optional |
| City / Province* | Short answer | |
| Highest educational attainment* | Dropdown | High school graduate / Senior high school graduate / College level (undergraduate) / College graduate / Postgraduate (Master's / PhD) |
| Course / Degree | Short answer | Help text: "Example: BSEd English, BS Psychology" |

### Section 3: Teaching experience
Description: *No experience? That's okay, we provide training!*

| Question | Type | Answers |
|---|---|---|
| Online ESL teaching experience* | Multiple choice | None, I'm new / Less than 6 months / 6 months – 1 year / 1–2 years / More than 2 years |
| Have you taught Chinese students before?* | Multiple choice | Yes / No |
| Have you taught young kids (ages 4–8) before? Online or face-to-face* | Multiple choice | Yes / No |
| Do you have a TESOL / TEFL certificate?* | Multiple choice | Yes / No / Currently taking one |
| Previous ESL companies or teaching jobs (if any) | Paragraph | |

### Section 4: Your setup and schedule
| Question | Type | Answers |
|---|---|---|
| Internet speed (Mbps)* | Short answer | Help: "Check at speedtest.net and type the DOWNLOAD speed, e.g. 25" |
| Backup in case of internet or power interruption* | Checkboxes | Pocket WiFi / mobile data · Second internet provider · Power bank / UPS / generator · None yet |
| Preferred work type* | Multiple choice | Part-time / Full-time |
| When are you available to teach? (Philippine time)* | Checkbox grid | **Rows:** Weekdays (Mon–Fri), Saturday, Sunday · **Columns:** Morning (8 AM–12 NN), Afternoon (1–5 PM), 5–7 PM, 7–9 PM, 9–10 PM |
| When can you start?* | Multiple choice | Immediately / Within 2 weeks / Within 1 month / More than 1 month |

### Section 5: Your CV and video introduction
**Section description:**
> 🎥 VIDEO PROMPT: "Imagine you're meeting a class of 5–7 year old students for the first time. Say hello and introduce yourself!"
> Tips: smile, use simple words and short sentences, show energy (gestures, props or a short song), record in landscape in a bright and quiet room, and keep it 1–2 minutes.

**Add these 2 upload questions by hand** (in both options). Click ➕, choose **File upload**, and click *Continue* when Google asks:

| Question | Settings |
|---|---|
| Upload your CV / Resume* | Allow only specific file types: **Document, PDF** · Max number of files: **1** · Max file size: **10 MB** |
| Upload your video introduction (1–2 minutes)* | Allow only specific file types: **Video** · Max number of files: **1** · Max file size: **1 GB** |

Then make sure this question sits **after** the two uploads (the script already adds it):

| Question | Type | Notes |
|---|---|---|
| Video link (only if the upload does not work) | Short answer | Help: "Optional. YouTube (Unlisted) or Google Drive link. Please make sure the link is viewable by anyone." |

> Tip: if many applicants say the video upload is hard, make the video upload **not required** and rely on the link question too.

### Section 6: Almost done!
| Question | Type | Answers |
|---|---|---|
| How did you hear about us?* | Multiple choice + "Other" | Facebook group / Facebook page / ad / Friend / referral / Job website |
| Privacy consent* | Checkbox (1 box) | "I agree that HiFive English may collect and use my information, CV and video only to review my application, in line with the Philippine Data Privacy Act of 2012." |

**After section 6:** set *"After section 6"* → **Submit form** (so normal applicants never see the "Not yet" page).

### Section 7: "Not yet" ending
**Title:** Thank you for your interest! 💛
**Description:** Our classes need a laptop/desktop with webcam, a headset, stable internet, a quiet space, and evening or weekend availability. Once you have everything ready, we'd love for you to apply again! Just click Submit to finish.

---

## Final settings (⚙️ Settings tab)
- **Responses → Collect email addresses:** *Verified*
- **Responses → Send responders a copy of their response:** *Always*
- **Responses → Limit to 1 response:** ON
- **Presentation → Show progress bar:** ON
- **Presentation → Confirmation message:**
  > Thank you for applying to HiFive English! 🎉 We review every application within 3–5 working days. If you are shortlisted, we will contact you by email or SMS to schedule a short demo class. Questions? Email us at esl.hifive@gmail.com
- **Responses tab → Link to Sheets** (the script does this already)

## Set up your review sheet
In the **HiFive Applicants** sheet, add 3 columns **to the right of the last form column**:

| Column | How to set it up |
|---|---|
| **Status** | Select the column → *Data → Data validation → Dropdown*: New, Shortlisted, Demo scheduled, Hired, Rejected, Not ready |
| **Score (1–5)** | Dropdown: 1, 2, 3, 4, 5 |
| **Notes** | Plain text |

Tips:
- Colour the Status dropdown options (e.g. green = Hired, red = Rejected) to see progress at a glance.
- *Data → Create a filter* lets you show only "New" applicants.
- CVs and videos are saved in Google Drive in a folder named after the form. The Sheet has a link to each file.
- **Free storage is 15 GB.** Every few months, delete the files of rejected applicants (your privacy notice promises a 12-month limit anyway).

## Test before sharing
1. Click 👁 **Preview** and send yourself a full test application, including a short video.
2. Test the "Not yet" path too.
3. Check that the row appears in the Sheet, then delete the test rows.
4. Click **Send → 🔗** and copy the link. Send it to me and I'll connect it to the website's Apply buttons.
