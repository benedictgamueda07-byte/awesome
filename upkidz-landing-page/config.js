/* =====================================================================
   UPKIDZ LANDING PAGE SETTINGS: edit these lines only.
   ===================================================================== */
window.SITE = {
  // Meta (Facebook) Pixel ID from Events Manager. "" = off.
  PIXEL_ID: "",

  // Where registrations go: Google Apps Script web-app URL or Formspree URL.
  // "" while testing (the form just goes to the thank-you page).
  FORM_ENDPOINT: "https://script.google.com/macros/s/AKfycbx5SnjpEgKyugU4CHqDMOz7FaJPttgMtUqlRdfLy1ivI6mRQXQt53690ckJsgVU9KbK/exec",

  // Main Messenger link, e.g. "https://m.me/upkidz". Used by the "Message us" buttons
  // on the landing page. "" = those buttons open a "Choose your branch" list instead.
  MESSENGER_URL: "",

  // Each branch's own Messenger link. The payment page sends parents to the branch they chose,
  // with a message already typed (child, program, and how they want to pay).
  // If a branch is "", the main MESSENGER_URL above is used instead.
  BRANCH_MESSENGER: {
    "Alaminos City": "https://m.me/UpKidzTutorialServices",
    "Lingayen": "https://m.me/upkidzlingayen",
    "Mangaldan": "https://m.me/61578627975275",
    "Urdaneta City": "https://m.me/61563898447548"
  },

  // Each branch's Facebook page (shown in the "Choose your branch" list).
  BRANCH_PAGES: {
    "Alaminos City": "https://www.facebook.com/UpKidzTutorialServices/",
    "Lingayen": "https://www.facebook.com/upkidzlingayen",
    "Mangaldan": "https://www.facebook.com/profile.php?id=61578627975275",
    "Urdaneta City": "https://www.facebook.com/profile.php?id=61563898447548"
  },

  // Page that lists your 11 branches (Facebook post, Google Maps list…). "" = buttons open Messenger instead.
  BRANCHES_URL: "",

  // Early-bird deadline (last day, YYYY-MM-DD). After this date the page switches by itself:
  // pay in full still gets ₱3,000 off; installments go to the regular price.
  PROMO_DEADLINE: "2026-12-31",

  // Yellow "sample" strip at the top. Set to false before going live.
  SHOW_SAMPLE_NOTICE: false,

  // Link shown on the thank-you page (e.g. your Facebook page). "" = hidden.
  NEXT_STEP_URL: ""
};
