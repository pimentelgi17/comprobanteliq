
/**
 * Placeholder: deja los botones listos para conectar después.
 */
(() => {
  const handlers = {
    login: () => console.log("[landing] login"),
    demo: () => console.log("[landing] demo"),
    signup: () => console.log("[landing] signup"),
    "enter-accountant": () => console.log("[landing] enter-accountant"),
    "enter-producer": () => console.log("[landing] enter-producer"),
  };

  document.addEventListener("click", (ev) => {
    const el = ev.target.closest("[data-action]");
    if (!el) return;
    ev.preventDefault();
    const action = el.getAttribute("data-action");
    handlers[action]?.();
  });
})();

