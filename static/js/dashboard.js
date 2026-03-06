/**
 * static/js/dashboard.js
 * UI-only stubs: no backend.
 */
(() => {
  const q = document.getElementById("q");
  const monthBtn = document.getElementById("monthBtn");

  q?.addEventListener("input", () => {
    // placeholder
  });

  monthBtn?.addEventListener("click", () => {
    console.log("[dashboard] month click");
  });

  document.addEventListener("click", (ev) => {
    const el = ev.target.closest("[data-action]");
    if (!el) return;
    ev.preventDefault();
    console.log("[dashboard]", el.getAttribute("data-action"));
  });
})();