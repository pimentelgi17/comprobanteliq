(() => {
  const routes = {
    login: "/ingresar",
    demo: "/registro",
    signup: "/registro",
    "enter-accountant": "/ingresar",
    "enter-producer": "/login-productores",
  };

  document.addEventListener("click", (ev) => {
    const el = ev.target.closest("[data-action]");
    if (!el) return;
    const action = el.getAttribute("data-action");
    const href = routes[action];
    if (!href) return;
    ev.preventDefault();
    window.location.href = href;
  });
})();
