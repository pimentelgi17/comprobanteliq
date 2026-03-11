(() => {
  console.log("[comprobantes_flow] loaded");

  const UPLOAD_FIELD = "pdfs";

  const pdfInput = document.getElementById("pdfs");
  const btnPick = document.getElementById("btnPick");
  const btnUpload = document.getElementById("btnUpload");
  const btnOcr = document.getElementById("btnOcr");
  const btnExportSinAjuste = document.getElementById("btnExportSinAjuste");
  const btnExportConAjuste = document.getElementById("btnExportConAjuste");
  const btnExportUnificado = document.getElementById("btnExportUnificado");
  const btnExportIvaSimpleTxt = document.getElementById("btnExportIvaSimpleTxt");

  const mes = document.getElementById("mes");
  const uploadHint = document.getElementById("uploadHint");
  const ocrHint = document.getElementById("ocrHint");
  const ocrProgressWrap = document.getElementById("ocrProgressWrap");
  const ocrProgressFill = document.getElementById("ocrProgressFill");
  const ocrProgressText = document.getElementById("ocrProgressText");
  const expHint = document.getElementById("expHint");
  const tbody = document.getElementById("tbody");
  const sumPdfs = document.getElementById("sumPdfs");
  const sumAnalizadas = document.getElementById("sumAnalizadas");
  const sumErrores = document.getElementById("sumErrores");
  const sumExport = document.getElementById("sumExport");

  let currentBatchId = null;
  let selectedFiles = [];
  let lastOcrErrorCount = 0;
  let csvExportadoLocal = false;
  let canExport = false;
  let ocrProgressTimer = null;
  let ocrProgressValue = 0;

  const setHint = (el, msg) => {
    if (el) el.textContent = msg ?? "";
  };

  const setOcrProgress = (value, statusText = "Analizando PDFs") => {
    const v = Math.max(0, Math.min(100, Math.round(value)));
    if (ocrProgressFill) ocrProgressFill.style.width = `${v}%`;
    if (ocrProgressText) ocrProgressText.textContent = `${statusText}... ${v}%`;
  };

  const startOcrProgress = () => {
    if (ocrProgressWrap) ocrProgressWrap.hidden = false;
    ocrProgressValue = 4;
    setOcrProgress(ocrProgressValue);
    if (ocrProgressTimer) clearInterval(ocrProgressTimer);
    ocrProgressTimer = setInterval(() => {
      const step = ocrProgressValue < 60 ? 4 : ocrProgressValue < 85 ? 2 : 1;
      ocrProgressValue = Math.min(95, ocrProgressValue + step);
      setOcrProgress(ocrProgressValue);
    }, 900);
  };

  const finishOcrProgress = (ok = true) => {
    if (ocrProgressTimer) {
      clearInterval(ocrProgressTimer);
      ocrProgressTimer = null;
    }
    if (ok) {
      setOcrProgress(100, "Analisis completado");
      return;
    }
    if (ocrProgressWrap) ocrProgressWrap.hidden = true;
    if (ocrProgressFill) ocrProgressFill.style.width = "0%";
    if (ocrProgressText) ocrProgressText.textContent = "Analizando PDFs... 0%";
  };

  const setExportButtons = (enabled) => {
    if (btnExportUnificado) btnExportUnificado.disabled = !enabled;
    if (btnExportSinAjuste) btnExportSinAjuste.disabled = !enabled;
    if (btnExportConAjuste) btnExportConAjuste.disabled = !enabled;
    if (btnExportIvaSimpleTxt) btnExportIvaSimpleTxt.disabled = !enabled;
  };

  const textOrEmpty = async (res) => {
    try {
      return await res.text();
    } catch {
      return "";
    }
  };

  const fetchOrThrow = async (res) => {
    if (res.ok) return res;
    const txt = await textOrEmpty(res);
    throw new Error(`HTTP ${res.status} ${res.statusText} ${txt}`.trim());
  };

  const escapeHtml = (value) =>
    String(value ?? "")
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;")
      .replaceAll("'", "&#39;");

  const setTableEmpty = (msg) => {
    if (!tbody) return;
    tbody.innerHTML = `<tr><td colspan="4" style="color:var(--muted);">${escapeHtml(msg)}</td></tr>`;
  };

  const renderLoteStatus = (totales) => {
    const pdfs = Number(totales?.pdfs || 0);
    const analizadas = Number(totales?.ocr_listos || 0);
    const pendientes = Number(totales?.pendientes_ocr || 0);
    const errores = Number(totales?.ocr_errores || 0);
    const listoExportar = Boolean(totales?.listo_exportar);
    const csvExportado = Boolean(totales?.csv_exportado) || csvExportadoLocal;

    if (sumPdfs) sumPdfs.textContent = String(pdfs);
    if (sumAnalizadas) sumAnalizadas.textContent = String(analizadas);

    if (sumErrores) {
      const erroresTotales = Math.max(errores, lastOcrErrorCount);
      if (erroresTotales > 0) {
        sumErrores.textContent = `Con ${erroresTotales} error(es) detectados`;
      } else if (analizadas > 0) {
        sumErrores.textContent = "Sin errores detectados";
      } else {
        sumErrores.textContent = "Analisis pendiente";
      }
    }

    if (sumExport) {
      if (csvExportado) {
        sumExport.textContent = "CSV exportado";
      } else if (listoExportar) {
        sumExport.textContent = "Listas para exportar";
      } else if (pdfs === 0) {
        sumExport.textContent = "Esperando PDFs para exportar";
      } else if (pendientes > 0) {
        sumExport.textContent = "Pendientes de analisis para exportar";
      } else {
        sumExport.textContent = "Revisar errores antes de exportar";
      }
    }
  };

  const renderLocalSelection = () => {
    if (!tbody) return;
    renderLoteStatus({
      pdfs: selectedFiles.length,
      ocr_listos: 0,
      pendientes_ocr: selectedFiles.length,
      ocr_errores: 0,
      listo_exportar: false,
    });
    canExport = false;
    setExportButtons(false);
    if (!selectedFiles.length) {
      setTableEmpty("Todavia no cargaste nada en esta sesion.");
      return;
    }

    const rows = selectedFiles
      .map(
        (f) =>
          `<tr>
            <td>${escapeHtml(f.name)}</td>
            <td style="color:var(--muted);">-</td>
            <td>Seleccionado (pendiente de subida)</td>
            <td style="color:var(--muted);">Subi los PDF para continuar</td>
          </tr>`
      )
      .join("");

    tbody.innerHTML = rows;
  };

  const renderBatchSummary = (summary) => {
    if (!tbody) return;

    const items = Array.isArray(summary?.items) ? summary.items : [];
    const csvExportado = Boolean(summary?.totales?.csv_exportado) || csvExportadoLocal;
    if (!items.length) {
      setTableEmpty("Todavia no hay comprobantes en este lote.");
      return;
    }

    const rows = items
      .map((item) => {
        const tipo = item?.tipo || "Sin tipo (falta OCR)";
        const estado = item?.estado || "PDF subido (falta OCR)";
        const accion = csvExportado
          ? "CSV exportado"
          : item?.estado_key === "ocr_listo"
            ? "Listo para exportar"
            : "Pendiente de analisis";

        return `<tr>
          <td>${escapeHtml(item?.archivo || "-")}</td>
          <td>${escapeHtml(tipo)}</td>
          <td>${escapeHtml(estado)}</td>
          <td>${escapeHtml(accion)}</td>
        </tr>`;
      })
      .join("");

    tbody.innerHTML = rows;
  };

  const refreshBatchSummary = async () => {
    if (!currentBatchId) {
      renderLocalSelection();
      return;
    }

    const qs = new URLSearchParams({ batch_id: currentBatchId });
    const res = await fetch(`/batch-resumen?${qs.toString()}`);
    await fetchOrThrow(res);

    const summary = await res.json();
    renderBatchSummary(summary);

    const t = summary?.totales;
    if (t && typeof t === "object") {
      renderLoteStatus(t);
      const pendientes = Number(t.pendientes_ocr || 0);
      const listos = Number(t.ocr_listos || 0);
      canExport = listos > 0 && pendientes === 0;
      setExportButtons(canExport);
      setHint(
        expHint,
        `Resumen lote: ${t.pdfs || 0} PDF(s), listos ${t.ocr_listos || 0}, pendientes ${t.pendientes_ocr || 0}.`
      );
    }
  };

  const enableActions = () => {
    const has = selectedFiles.length > 0;
    if (btnUpload) btnUpload.disabled = !has;
    if (btnOcr) btnOcr.disabled = !has;
  };

  const buildFormData = (fieldName, files) => {
    const fd = new FormData();
    for (const f of files) fd.append(fieldName, f);

    if (currentBatchId) fd.append("batch_id", currentBatchId);
    if (mes?.value) fd.append("mes", mes.value);

    return fd;
  };

  const postMultipartJson = async (url, fieldName, files) => {
    const res = await fetch(url, { method: "POST", body: buildFormData(fieldName, files) });
    await fetchOrThrow(res);
    return await res.json();
  };

  const uploadInChunks = async (url, fieldName, files, chunkSize = 10) => {
    for (let i = 0; i < files.length; i += chunkSize) {
      const chunk = files.slice(i, i + chunkSize);
      setHint(uploadHint, `Subiendo ${i + 1}-${Math.min(i + chunkSize, files.length)} / ${files.length}...`);
      const j = await postMultipartJson(url, fieldName, chunk);
      if (j?.batch_id) currentBatchId = j.batch_id;
    }
  };

  const downloadBlobResponse = async (res, fallbackName) => {
    const blob = await res.blob();
    const cd = res.headers.get("content-disposition") || "";
    const match = cd.match(/filename="?([^"]+)"?/i);
    const filename = match?.[1] || fallbackName;

    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(a.href);
  };

  const extractFilenameFromJson = (j) => {
    if (!j || typeof j !== "object") return null;
    const cand = j.nombre || j.filename || j.file || j.archivo || j.path || j.ruta || j.reporte;
    if (!cand) return null;
    const s = String(cand);
    return s.includes("/") ? s.split("/").pop() : s;
  };

  const exportArca = async (mode = "unificado") => {
    const mm = mes?.value || "periodo";
    const fallbackName = `arca_${mm}.csv`;

    const fd = new FormData();
    if (!currentBatchId) throw new Error("Primero subi PDFs (no hay lote activo).");
    fd.append("batch_id", currentBatchId);
    fd.append("export_mode", mode);

    const res = await fetch("/export-arca", { method: "POST", body: fd });
    await fetchOrThrow(res);

    const ct = (res.headers.get("content-type") || "").toLowerCase();

    if (ct.includes("application/json")) {
      const j = await res.json().catch(() => null);

      if (j?.errores?.length) {
        console.warn("Errores export:", j.errores);
        setHint(expHint, `Exporto, pero ${j.errores.length} PDF(s) fallaron. Ver consola (F12).`);
      }

      const nombre = extractFilenameFromJson(j);
      if (!nombre) {
        throw new Error(`Export devolvio JSON sin nombre de archivo: ${JSON.stringify(j)}`);
      }

      const a = document.createElement("a");
      a.href = `/descargar/${encodeURIComponent(nombre)}`;
      a.download = nombre;
      document.body.appendChild(a);
      a.click();
      a.remove();
      return;
    }

    await downloadBlobResponse(res, fallbackName);
  };

  const exportIvaSimpleTxt = async (mode = "unificado") => {
    const fallbackName = `iva_simple_${mode}.zip`;

    const fd = new FormData();
    if (!currentBatchId) throw new Error("Primero subi PDFs (no hay lote activo).");
    fd.append("batch_id", currentBatchId);
    fd.append("export_mode", mode);

    const res = await fetch("/export-iva-simple-txt", { method: "POST", body: fd });
    await fetchOrThrow(res);

    const ct = (res.headers.get("content-type") || "").toLowerCase();
    if (ct.includes("application/json")) {
      const j = await res.json().catch(() => null);
      const nombre = extractFilenameFromJson(j);
      if (!nombre) {
        throw new Error(`Export TXT devolvio JSON sin nombre de archivo: ${JSON.stringify(j)}`);
      }
      const a = document.createElement("a");
      a.href = `/descargar/${encodeURIComponent(nombre)}`;
      a.download = nombre;
      document.body.appendChild(a);
      a.click();
      a.remove();
      return;
    }

    await downloadBlobResponse(res, fallbackName);
  };

  btnPick?.addEventListener("click", () => pdfInput?.click());

  pdfInput?.addEventListener("change", () => {
    selectedFiles = pdfInput.files ? Array.from(pdfInput.files) : [];
    currentBatchId = null;
    lastOcrErrorCount = 0;
    csvExportadoLocal = false;
    canExport = false;
    setHint(uploadHint, selectedFiles.length ? `Seleccionados: ${selectedFiles.length} PDF(s)` : "");
    setHint(ocrHint, "");
    finishOcrProgress(false);
    setHint(expHint, "Analiza los PDFs para habilitar la descarga de CSV.");
    setExportButtons(false);
    enableActions();
    renderLocalSelection();
  });

  btnUpload?.addEventListener("click", async () => {
    if (!selectedFiles.length) return;

    setHint(uploadHint, "Subiendo PDFs...");
    try {
      currentBatchId = null;
      lastOcrErrorCount = 0;
      csvExportadoLocal = false;
      canExport = false;
      setExportButtons(false);
      await uploadInChunks("/subir-pdf", UPLOAD_FIELD, selectedFiles, 10);
      setHint(uploadHint, "PDFs subidos.");
      finishOcrProgress(false);
      setHint(expHint, "Analiza los PDFs para habilitar la descarga de CSV.");
      await refreshBatchSummary();
    } catch (e) {
      setHint(uploadHint, `Error subiendo: ${String(e?.message || e)}`);
    }
  });

  btnOcr?.addEventListener("click", async () => {
    setHint(ocrHint, "Analizando PDFs...");
    startOcrProgress();
    try {
      if (!currentBatchId) throw new Error("Primero subi PDFs (no hay lote activo).");

      const fd = new FormData();
      fd.append("batch_id", currentBatchId);

      const res = await fetch("/ocr-lote", { method: "POST", body: fd });
      await fetchOrThrow(res);
      const data = await res.json().catch(() => null);
      const procesados = Number(data?.procesados || 0);
      const errores = Array.isArray(data?.errores) ? data.errores.length : 0;
      lastOcrErrorCount = errores;
      csvExportadoLocal = false;
      if (errores === 0) {
        setHint(ocrHint, `Se analizaron ${procesados} PDF(s) sin errores.`);
      } else {
        setHint(ocrHint, `Se analizaron ${procesados} PDF(s) con ${errores} error(es).`);
      }
      finishOcrProgress(true);
      await refreshBatchSummary();
    } catch (e) {
      finishOcrProgress(false);
      setHint(ocrHint, `Error OCR: ${String(e?.message || e)}`);
    }
  });

  const runExport = async (mode, label) => {
    if (!canExport) {
      setHint(expHint, "Primero analiza los PDFs. La descarga se habilita al finalizar.");
      return;
    }
    setHint(expHint, "Generando CSV...");
    try {
      await exportArca(mode);
      csvExportadoLocal = true;
      setHint(expHint, `Export ${label} OK (descargando).`);
      await refreshBatchSummary();
    } catch (e) {
      setHint(expHint, `Error exportando: ${String(e?.message || e)}`);
    }
  };

  btnExportSinAjuste?.addEventListener("click", async () => runExport("sin_ajuste", "sin ajuste"));
  btnExportConAjuste?.addEventListener("click", async () => runExport("con_ajuste", "con ajuste"));
  btnExportUnificado?.addEventListener("click", async () => runExport("unificado", "unificado"));
  btnExportIvaSimpleTxt?.addEventListener("click", async () => {
    if (!canExport) {
      setHint(expHint, "Primero analiza los PDFs. La descarga se habilita al finalizar.");
      return;
    }
    setHint(expHint, "Generando TXT IVA Simple...");
    try {
      await exportIvaSimpleTxt("unificado");
      setHint(expHint, "Export TXT IVA Simple OK (descargando).");
    } catch (e) {
      setHint(expHint, `Error exportando TXT: ${String(e?.message || e)}`);
    }
  });

  enableActions();
  setExportButtons(false);
  setHint(expHint, "Analiza los PDFs para habilitar la descarga de CSV.");
  renderLocalSelection();
})();
