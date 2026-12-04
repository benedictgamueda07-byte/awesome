/**
 * HiFive English – creates the teacher application Google Form + response Sheet.
 *
 * HOW TO USE (signed in as esl.hifive@gmail.com):
 *  1. Go to https://script.google.com  →  New project
 *  2. Delete everything, paste this whole file, click 💾 Save
 *  3. Click ▶ Run  (allow the permissions it asks for)
 *  4. Open "Execution log" → copy the links it prints
 *  5. Open the form EDIT link and add the 2 file-upload questions
 *     (Google does not allow scripts to create upload questions – see FORM-GUIDE.md, Section 5)
 */
function createHiFiveForm() {
  const form = FormApp.create('HiFive English – Home-Based ESL Teacher Application');
  form.setDescription(
    'Thank you for your interest in teaching with HiFive English! 🖐️\n\n' +
    'We teach English online to kids aged 5–7 in China. This application takes about 10 minutes.\n' +
    'Please prepare your CV and a 1–2 minute video introduction.\n\n' +
    'Applying is 100% FREE. We will never ask you for payment.'
  );
  form.setCollectEmail(true);
  form.setLimitOneResponsePerUser(true);
  form.setProgressBar(true);
  form.setAllowResponseEdits(false);
  form.setConfirmationMessage(
    'Thank you for applying to HiFive English! 🎉\n\n' +
    'We review every application within 3–5 working days. If you are shortlisted, ' +
    'we will contact you by email or SMS to schedule a short demo class.\n\n' +
    'Questions? Email us at esl.hifive@gmail.com'
  );

  // ---------- Section 1: Quick check ----------
  const quick = form.addMultipleChoiceItem()
    .setTitle('Quick check: Do you have ALL of the following?')
    .setHelpText(
      '✔ Laptop or desktop with a webcam\n' +
      '✔ Headset with a microphone\n' +
      '✔ Stable internet (10 Mbps or faster)\n' +
      '✔ Quiet, well-lit place to teach\n' +
      '✔ Available on weekday evenings and/or weekends'
    )
    .setRequired(true);

  // ---------- Section 2: Personal details ----------
  form.addPageBreakItem().setTitle('About you');
  form.addTextItem().setTitle('Full name').setRequired(true);
  form.addTextItem().setTitle('Mobile number')
    .setHelpText('Example: 09171234567')
    .setValidation(FormApp.createTextValidation()
      .setHelpText('Please enter a valid PH mobile number, e.g. 09171234567')
      .requireTextMatchesPattern('^(09|\\+639)\\d{9}$').build())
    .setRequired(true);
  form.addTextItem().setTitle('Facebook profile link or Messenger name').setHelpText('Optional, so we can message you easily');
  form.addTextItem().setTitle('City / Province').setRequired(true);
  form.addListItem().setTitle('Highest educational attainment')
    .setChoiceValues(['High school graduate', 'Senior high school graduate', 'College level (undergraduate)', 'College graduate', 'Postgraduate (Master\'s / PhD)'])
    .setRequired(true);
  form.addTextItem().setTitle('Course / Degree').setHelpText('Example: BSEd English, BS Psychology');

  // ---------- Section 3: Teaching experience ----------
  form.addPageBreakItem().setTitle('Teaching experience').setHelpText('No experience? That\'s okay, we provide training!');
  form.addMultipleChoiceItem().setTitle('Online ESL teaching experience')
    .setChoiceValues(['None, I\'m new', 'Less than 6 months', '6 months – 1 year', '1–2 years', 'More than 2 years'])
    .setRequired(true);
  form.addMultipleChoiceItem().setTitle('Have you taught Chinese students before?')
    .setChoiceValues(['Yes', 'No']).setRequired(true);
  form.addMultipleChoiceItem().setTitle('Have you taught young kids (ages 4–8) before? Online or face-to-face')
    .setChoiceValues(['Yes', 'No']).setRequired(true);
  form.addMultipleChoiceItem().setTitle('Do you have a TESOL / TEFL certificate?')
    .setChoiceValues(['Yes', 'No', 'Currently taking one']).setRequired(true);
  form.addParagraphTextItem().setTitle('Previous ESL companies or teaching jobs (if any)');

  // ---------- Section 4: Setup & schedule ----------
  form.addPageBreakItem().setTitle('Your setup and schedule');
  form.addTextItem().setTitle('Internet speed (Mbps)')
    .setHelpText('Check at speedtest.net and type the DOWNLOAD speed, e.g. 25')
    .setRequired(true);
  form.addCheckboxItem().setTitle('Backup in case of internet or power interruption')
    .setChoiceValues(['Pocket WiFi / mobile data', 'Second internet provider', 'Power bank / UPS / generator', 'None yet'])
    .setRequired(true);
  form.addMultipleChoiceItem().setTitle('Preferred work type')
    .setChoiceValues(['Part-time', 'Full-time']).setRequired(true);
  form.addCheckboxGridItem().setTitle('When are you available to teach? (Philippine time)')
    .setHelpText('Tick all the time slots you can teach every week.')
    .setRows(['Weekdays (Mon–Fri)', 'Saturday', 'Sunday'])
    .setColumns(['Morning (8 AM–12 NN)', 'Afternoon (1–5 PM)', '5–7 PM', '7–9 PM', '9–10 PM'])
    .setRequired(true);
  form.addMultipleChoiceItem().setTitle('When can you start?')
    .setChoiceValues(['Immediately', 'Within 2 weeks', 'Within 1 month', 'More than 1 month']).setRequired(true);

  // ---------- Section 5: CV & video (upload questions added by hand) ----------
  form.addPageBreakItem().setTitle('Your CV and video introduction')
    .setHelpText(
      '🎥 VIDEO PROMPT:\n"Imagine you\'re meeting a class of 5–7 year old students for the first time. Say hello and introduce yourself!"\n\n' +
      'Tips: smile, use simple words and short sentences, show energy (gestures, props or a short song), ' +
      'record in landscape in a bright and quiet room, and keep it 1–2 minutes.'
    );
  form.addTextItem().setTitle('Video link (only if the upload does not work)')
    .setHelpText('Optional. YouTube (Unlisted) or Google Drive link. Please make sure the link is viewable by anyone.');

  // ---------- Section 6: Final ----------
  form.addPageBreakItem().setTitle('Almost done!');
  form.addMultipleChoiceItem().setTitle('How did you hear about us?')
    .setChoiceValues(['Facebook group', 'Facebook page / ad', 'Friend / referral', 'Job website'])
    .showOtherOption(true).setRequired(true);
  form.addCheckboxItem().setTitle('Privacy consent')
    .setHelpText('Read our privacy notice on our website. We keep applications for up to 12 months.')
    .setChoiceValues(['I agree that HiFive English may collect and use my information, CV and video only to review my application, in line with the Philippine Data Privacy Act of 2012.'])
    .setRequired(true);

  // ---------- "Not ready yet" ending ----------
  const notReady = form.addPageBreakItem()
    .setTitle('Thank you for your interest! 💛')
    .setHelpText(
      'Our classes need a laptop/desktop with webcam, a headset, stable internet, a quiet space, and evening or weekend availability.\n\n' +
      'Once you have everything ready, we\'d love for you to apply again! Just click Submit to finish.'
    );
  notReady.setGoToPage(FormApp.PageNavigationType.SUBMIT); // finishing the main form skips this page

  quick.setChoices([
    quick.createChoice('Yes, I have all of them', FormApp.PageNavigationType.CONTINUE),
    quick.createChoice('Not yet', notReady),
  ]);

  // ---------- Response sheet ----------
  const ss = SpreadsheetApp.create('HiFive Applicants');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  Logger.log('✅ Done!');
  Logger.log('EDIT the form (add the 2 upload questions): ' + form.getEditUrl());
  Logger.log('LINK for the website (APPLY_URL):            ' + form.getPublishedUrl());
  Logger.log('Applicants sheet:                             ' + ss.getUrl());
}
