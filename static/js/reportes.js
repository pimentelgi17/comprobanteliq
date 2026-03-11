(() => {
  const btnRefresh = document.getElementById("btnRefreshReport");
  const btnExportCsv = document.getElementById("btnExportCsv");
  const btnExportExcel = document.getElementById("btnExportExcel");
  const reportBatchMeta = document.getElementById("reportBatchMeta");
  const reportFeedback = document.getElementById("reportFeedback");
  const reportTableBody = document.getElementById("reportTableBody");
  const sumComprobantes = document.getElementById("sumComprobantes");
  const sumOrigen = document.getElementById("sumOrigen");
  const sumDestino = document.getElementById("sumDestino");
  const sumRutas = document.getElementById("sumRutas");

  let currentBatchId = null;

  const escapeHtml = (value) =>
    String(value ?? "")
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;")
      .replaceAll("'", "&#39;");

  const setButtons = (enabled) => {
    if (btnExportCsv) btnExportCsv.disabled = !enabled;
    if (btnExportExcel) btnExportExcel.disabled = !enabled;
  };

  const setEmpty = (message) => {
    if (!reportTableBody) return;
    reportTableBody.innerHTML = `<tr><td colspan="7" style="color:var(--muted);">${escapeHtml(message)}</td></tr>`;
  };

  const updateTotals = (totales) => {
    if (sumComprobantes) sumComprobantes.textContent = String(totales?.comprobantes || 0);
    if (sumOrigen) sumOrigen.textContent = String(totales?.con_origen || 0);
    if (sumDestino) sumDestino.textContent = String(totales?.con_destino || 0);
    if (sumRutas) sumRutas.textContent = String(totales?.rutas_completas || 0);
  };

  const renderRows = (items) => {
    if (!reportTableBody) return;
    if (!Array.isArray(items) || !items.length) {
      setEmpty("No hay comprobantes disponibles para este reporte.");
      return;
    }

    reportTableBody.innerHTML = items
      .map(
        (item) => `<tr>
          <td>${escapeHtml(item?.fecha_emision || "-")}</td>
          <td>${escapeHtml(item?.numero_comprobante || "-")}</td>
          <td>${escapeHtml(item?.denominacion_comprador || "-")}</td>
          <td>${escapeHtml(item?.grano || "-")}</td>
          <td>${escapeHtml(item?.origen || "-")}</td>
          <td>${escapeHtml(item?.destino || "-")}</td>
          <td>${escapeHtml(item?.archivo || "-")}</td>
        </tr>`
      )
      .join("");
  };

  const fetchReport = async () => {
    reportFeedback.textContent = "Cargando reporte...";
    setButtons(false);

    const res = await fetch("/api/reportes/origen-destino");
    if (!res.ok) {
      let detail = "No pudimos cargar el reporte.";
      try {
        const data = await res.json();
        detail = data?.detail || detail;
      } catch {}
      throw new Error(detail);
    }

    const data = await res.json();
    currentBatchId = data?.batch_id || null;
    updateTotals(data?.totales || {});
    renderRows(data?.items || []);

    const errores = Array.isArray(data?.errores) ? data.errores.length : 0;
    if (reportBatchMeta) {
      reportBatchMeta.textContent = currentBatchId
        ? `Lote analizado: ${currentBatchId}`
        : "Sin lote disponible";
    }

    if (reportFeedback) {
      reportFeedback.textContent = errores
        ? `Reporte cargado con ${errores} archivo(s) que no pudieron leerse.`
        : "Reporte listo para controlar y descargar.";
    }

    setButtons(Boolean((data?.items || []).length));
  };

  const downloadReport = (format) => {
    if (!currentBatchId) return;
    const qs = new URLSearchParams({ formato: format, batch_id: currentBatchId });
    window.location.href = `/reportes/origen-destino/export?${qs.toString()}`;
  };

  btnRefresh?.addEventListener("click", async () => {
    try {
      await fetchReport();
    } catch (error) {
      updateTotals({});
      setEmpty(error?.message || "No pudimos cargar el reporte.");
      reportFeedback.textContent = error?.message || "No pudimos cargar el reporte.";
      if (reportBatchMeta) reportBatchMeta.textContent = "Sin lote disponible";
    }
  });

  btnExportCsv?.addEventListener("click", () => downloadReport("csv"));
  btnExportExcel?.addEventListener("click", () => downloadReport("xlsx"));

  fetchReport().catch((error) => {
    updateTotals({});
    setEmpty(error?.message || "Todavia no hay lotes procesados.");
    reportFeedback.textContent = error?.message || "Todavia no hay lotes procesados.";
    if (reportBatchMeta) reportBatchMeta.textContent = "Sin lote disponible";
  });
})();
