// Navigation drawer: open on wide screens, closed on narrow ones; highlights the section in view.
const body = document.body;
const toggle = document.querySelector(".nav-toggle");
const narrow = matchMedia("(max-width: 1000px)");
function setNav(open) {
  body.classList.toggle("nav-closed", !open);
  toggle.setAttribute("aria-expanded", String(open));
}
setNav(!narrow.matches);
narrow.addEventListener("change", (e) => setNav(!e.matches));
toggle.addEventListener("click", () => setNav(body.classList.contains("nav-closed")));
document.querySelectorAll("nav a").forEach((a) =>
  a.addEventListener("click", () => { if (narrow.matches) setNav(false); }));

const links = new Map([...document.querySelectorAll('nav a[href^="#"]')].map((a) => [a.hash.slice(1), a]));
const seen = new IntersectionObserver((entries) => {
  for (const e of entries) {
    if (!e.isIntersecting) continue;
    links.forEach((a) => a.removeAttribute("aria-current"));
    links.get(e.target.id)?.setAttribute("aria-current", "true");
  }
}, { rootMargin: "-10% 0px -80% 0px" });
links.forEach((_, id) => { const el = document.getElementById(id); if (el && id !== "top") seen.observe(el); });

// Size chart tooltips, by pointer and by keyboard focus.
const tip = document.querySelector(".tip");
function show(bar, x, y) {
  tip.textContent = bar.dataset.tip;
  tip.hidden = false;
  tip.style.left = `${x + 12}px`;
  tip.style.top = `${y - 36}px`;
}
document.querySelectorAll(".bar").forEach((bar) => {
  bar.addEventListener("pointermove", (e) => show(bar, e.clientX, e.clientY));
  bar.addEventListener("pointerleave", () => { tip.hidden = true; });
  bar.addEventListener("focus", () => { const r = bar.getBoundingClientRect(); show(bar, r.right, r.top); });
  bar.addEventListener("blur", () => { tip.hidden = true; });
});
