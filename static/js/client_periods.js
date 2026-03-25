(() => {
  const clientContext = document.getElementById("clientContext");
  const buttons = Array.from(document.querySelectorAll(".js-delete-period"));
  const clientId = clientContext?.dataset?.clientId || "";
  if (!clientId || !buttons.length) return;

  buttons.forEach((button) => {
    button.addEventListener("click", async () => {
      const period = button.dataset.period || "";
      if (!period) return;

      const confirmed = window.confirm(
        `Vas a eliminar el periodo ${period}. Se borraran PDFs, comprobantes y exportaciones asociadas.`
      );
      if (!confirmed) return;

      const original = button.textContent;
      button.disabled = true;
      button.textContent = "Eliminando...";

      try {
        const res = await fetch(`/clientes/${encodeURIComponent(clientId)}/periodos/${encodeURIComponent(period)}/eliminar`, {
          method: "POST",
        });
        if (!res.ok) {
          let message = "No pudimos eliminar el periodo.";
          try {
            const payload = await res.json();
            message = payload?.detail || message;
          } catch {}
          throw new Error(message);
        }
        window.location.reload();
      } catch (error) {
        button.disabled = false;
        button.textContent = error?.message || original;
        setTimeout(() => {
          button.textContent = original;
        }, 2400);
      }
    });
  });
})();
