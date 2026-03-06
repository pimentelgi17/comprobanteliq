/**
 * static/js/auth.js
 * UI-only: toggle de contraseña.
 */
(() => {
  const btn = document.querySelector("[data-toggle-password]");
  const input = document.getElementById("password");
  if (!btn || !input) return;

  btn.addEventListener("click", () => {
    input.type = input.type === "password" ? "text" : "password";
  });
})();