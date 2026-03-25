(() => {
  const buttons = Array.from(document.querySelectorAll(".js-reexport"));
  if (!buttons.length) return;

  const downloadFromJson = (payload) => {
    const filename = payload?.reporte || payload?.filename || payload?.archivo;
    if (!filename) {
      throw new Error("La exportacion no devolvio archivo.");
    }
    const a = document.createElement("a");
    a.href = `/descargar/${encodeURIComponent(filename)}`;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
  };

  const runReexport = async (button) => {
    const batchId = button.dataset.batchId || "";
    const exportKind = button.dataset.exportKind || "";
    if (!batchId || !exportKind) return;

    const original = button.textContent;
    button.disabled = true;
    button.textContent = "Generando...";

    try {
      const fd = new FormData();
      fd.append("batch_id", batchId);
      fd.append("export_mode", "unificado");

      const endpoint = exportKind === "iva" ? "/export-iva-simple-txt" : "/export-arca";
      const res = await fetch(endpoint, { method: "POST", body: fd });
      if (!res.ok) {
        let message = "No pudimos regenerar la exportacion.";
        try {
          const payload = await res.json();
          message = payload?.detail?.mensaje || payload?.detail || message;
        } catch {}
        throw new Error(message);
      }

      const payload = await res.json();
      downloadFromJson(payload);
      button.textContent = "Descargando...";
    } catch (error) {
      button.textContent = error?.message || "Error";
      setTimeout(() => {
        button.textContent = original;
      }, 2200);
      return;
    }

    setTimeout(() => {
      button.disabled = false;
      button.textContent = original;
    }, 1200);
  };

  buttons.forEach((button) => {
    button.addEventListener("click", () => {
      runReexport(button);
    });
  });
})();
