/* =====================================================================
   UPKIDZ LANDING PAGE SETTINGS: edit these lines only.
   ===================================================================== */
window.SITE = {
  // Meta (Facebook) Pixel ID from Events Manager. "" = off.
  PIXEL_ID: "",

  // Where registrations go: Google Apps Script web-app URL or Formspree URL.
  // "" while testing (the form just goes to the thank-you page).
  FORM_ENDPOINT: "",

  // Messenger link, e.g. "https://m.me/upkidz". Used by every "Message us" button,
  // and by the payment page's "Send on Messenger" button (it adds the registration details).
  MESSENGER_URL: "",

  // Online payment links (GCash/Maya/bank), e.g. from Xendit, PayMongo or Maya Business.
  // Make one link for each amount. "" = button does nothing yet.
  PAY_RESERVATION_URL: "",        // ₱5,700 reservation (both programs)
  PAY_FULL_URL: "",               // ₱15,700 Toddler full payment
  PAY_FULL_PRESCHOOL_URL: "",     // ₱21,700 Preschool full payment

  // Page that lists your 11 branches (Facebook post, Google Maps list…). "" = buttons open Messenger instead.
  BRANCHES_URL: "",

  // Early-bird deadline (last day, YYYY-MM-DD). After this date the countdown strip hides itself; update prices by hand.
  PROMO_DEADLINE: "2026-12-31",

  // Yellow "sample" strip at the top. Set to false before going live.
  SHOW_SAMPLE_NOTICE: false,

  // Link shown on the thank-you page (e.g. your Facebook page). "" = hidden.
  NEXT_STEP_URL: ""
};
