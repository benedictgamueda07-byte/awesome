// ============================================================
//  SETTINGS – edit these two lines
// ============================================================
// Paste your Google Form link here. While it's empty, the Apply
// buttons open an email to you instead.
const APPLY_URL = "";
const CONTACT_EMAIL = "hifive.english@outlook.com";
// ============================================================

const applyHref = APPLY_URL ||
  `mailto:${CONTACT_EMAIL}?subject=${encodeURIComponent("Application - Home-Based ESL Teacher")}` +
  `&body=${encodeURIComponent("Hi HiFive English,\n\nI'd like to apply. My CV and video introduction are attached.\n\nName:\nMobile number:\nAvailable schedule:\n")}`;

document.querySelectorAll("[data-apply]").forEach((a) => {
  a.href = applyHref;
  if (APPLY_URL) { a.target = "_blank"; a.rel = "noopener"; }
});

// Header shadow on scroll
const header = document.querySelector(".header");
addEventListener("scroll", () => header.classList.toggle("scrolled", scrollY > 10), { passive: true });

// "Am I ready?" checker
const checker = document.getElementById("checker");
if (checker) {
  const boxes = checker.querySelectorAll("input[type=checkbox]");
  const bar = checker.querySelector(".meter div");
  const result = checker.querySelector(".checker-result");
  const btn = checker.querySelector(".btn");
  const update = () => {
    const done = [...boxes].filter((b) => b.checked).length;
    bar.style.width = `${(done / boxes.length) * 100}%`;
    if (done === boxes.length) {
      result.textContent = "🎉 You're ready! Go ahead and apply.";
      btn.setAttribute("aria-disabled", "false");
    } else {
      result.textContent = done === 0 ? "Tick the boxes to check."
        : `${done} of ${boxes.length} ✓ Almost there!`;
      btn.setAttribute("aria-disabled", "true");
    }
  };
  boxes.forEach((b) => b.addEventListener("change", update));
}

// Fade sections in as you scroll
const io = new IntersectionObserver((entries) => {
  entries.forEach((e) => { if (e.isIntersecting) { e.target.classList.add("visible"); io.unobserve(e.target); } });
}, { threshold: 0.15 });
document.querySelectorAll(".reveal").forEach((el) => io.observe(el));

document.getElementById("year").textContent = new Date().getFullYear();
