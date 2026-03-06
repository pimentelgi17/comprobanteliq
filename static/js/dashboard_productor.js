/**
 * static/js/dashboard_productor.js
 * UI-only stubs.
 */
(() => {
  document.addEventListener("click", (ev) => {
    const el = ev.target.closest("[data-action]");
    if (!el) return;
    ev.preventDefault();
    console.log("[producer-dashboard]", el.getAttribute("data-action"));
  });
})();