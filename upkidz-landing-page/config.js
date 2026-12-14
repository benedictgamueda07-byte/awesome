/* =====================================================================
   UPKIDZ LANDING PAGE SETTINGS: edit these lines only.
   ===================================================================== */
window.SITE = {
  // Meta (Facebook) Pixel ID from Events Manager. "" = off.
  PIXEL_ID: "",

  // Where registrations go: Google Apps Script web-app URL or Formspree URL.
  // "" while testing (the form just goes to the thank-you page).
  FORM_ENDPOINT: "",

  // Main Messenger link, e.g. "https://m.me/upkidz". Used by the "Message us" buttons
  // on the landing page (before a parent picks a branch). "" = those buttons stay hidden.
  MESSENGER_URL: "",

  // Each branch's own Messenger link. The payment page sends parents to the branch they chose,
  // with a message already typed (child, program, and how they want to pay).
  // If a branch is "", the main MESSENGER_URL above is used instead.
  BRANCH_MESSENGER: {
    "Alaminos City": "",
    "Lingayen": "",
    "Mangaldan": "",
    "Urdaneta City": ""
  },

  // Page that lists your 11 branches (Facebook post, Google Maps list…). "" = buttons open Messenger instead.
  BRANCHES_URL: "",

  // Early-bird deadline (last day, YYYY-MM-DD). After this date the countdown strip hides itself; update prices by hand.
  PROMO_DEADLINE: "2026-12-31",

  // Yellow "sample" strip at the top. Set to false before going live.
  SHOW_SAMPLE_NOTICE: false,

  // Link shown on the thank-you page (e.g. your Facebook page). "" = hidden.
  NEXT_STEP_URL: ""
};
