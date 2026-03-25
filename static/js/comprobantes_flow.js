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
  const btnExportIvaSimpleAmbosTxt = document.getElementById("btnExportIvaSimpleAmbosTxt");
  const btnExportComprasGastosCsv = document.getElementById("btnExportComprasGastosCsv");
  const btnUpgrade = document.getElementById("btnUpgrade");
  const planBanner = document.getElementById("planBanner");
  const clientContext = document.getElementById("clientContext");
  const planPill = document.getElementById("planPill");
  const planTitle = document.getElementById("planTitle");
  const planText = document.getElementById("planText");
  const planQuota = document.getElementById("planQuota");
  const billingHelp = document.getElementById("billingHelp");
  const processingPeriod = document.getElementById("processingPeriod");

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
  const summaryPageSize = document.getElementById("summaryPageSize");
  const summaryCount = document.getElementById("summaryCount");
  const currentClientId = clientContext?.dataset?.clientId || null;
  const activeBatchId = clientContext?.dataset?.activeBatchId || null;
  const activePeriod = clientContext?.dataset?.activePeriod || null;

  let currentBatchId = null;
  let selectedFiles = [];
  let lastOcrErrorCount = 0;
  let csvExportadoLocal = false;
  let canExport = false;
  let ocrProgressTimer = null;
  let ocrProgressValue = 0;
  let accountState = null;
  let latestSummary = null;

  const persistBatchId = (batchId) => {
    if (!batchId) return;
    try {
      window.localStorage.setItem("pimex_last_batch_id", batchId);
    } catch {}
  };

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
    if (btnExportIvaSimpleAmbosTxt) btnExportIvaSimpleAmbosTxt.disabled = !enabled;
    if (btnExportComprasGastosCsv) btnExportComprasGastosCsv.disabled = !enabled;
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
    let detail = txt;
    try {
      const parsed = JSON.parse(txt);
      detail = parsed?.detail || parsed?.message || txt;
    } catch {}
    throw new Error(`${detail || `HTTP ${res.status} ${res.statusText}`}`.trim());
  };

  const syncUploadAvailability = () => {
    const has = selectedFiles.length > 0;
    const canUpload = Boolean(accountState?.access?.can_upload);
    if (btnUpload) btnUpload.disabled = !(has && canUpload);
    if (btnOcr) btnOcr.disabled = !(has && canUpload);
    if (!canUpload && selectedFiles.length) {
      setHint(uploadHint, accountState?.access?.status_text || "Tu acceso no permite subir mas PDFs.");
    }
  };

  const showBillingFeedback = () => {
    const billingStatus = (planBanner?.dataset?.billingStatus || "").toLowerCase();
    if (!billingStatus) return;
    if (billingStatus === "approved") {
      setHint(expHint, "Pago aprobado. Tu plan ya esta activo.");
      return;
    }
    if (billingStatus === "pending") {
      setHint(expHint, "El pago quedo pendiente. Mercado Pago nos avisara cuando se acredite.");
      return;
    }
    if (billingStatus === "reports_locked") {
      setHint(expHint, "Los reportes extra forman parte del plan pago. En demo solo esta habilitado Comprobantes.");
      return;
    }
    setHint(expHint, "El pago no se completo. Podes intentarlo de nuevo cuando quieras.");
  };

  const renderAccount = (user) => {
    accountState = user || null;
    const access = user?.access;
    if (!access) return;

    const features = access.features || {};
    const quotaRemaining = Number(access.quota_remaining ?? 0);
    const quotaTotal = Number(access.quota_total ?? 0);
    const quotaUsed = Number(access.quota_used ?? 0);
    const isPaid = Boolean(access.is_paid);

    if (planPill) planPill.textContent = isPaid ? "Suscripcion activa" : (access.plan_label || "Demo");
    if (planTitle) planTitle.textContent = access.plan_label || "Estado de cuenta";
    if (planText) {
      planText.textContent = (access.status_text || "").trim();
    }
    if (planQuota) {
      planQuota.textContent = quotaTotal > 0 ? String(quotaRemaining) : "Sin limite";
    }
    if (btnUpgrade) {
      btnUpgrade.hidden = isPaid;
      btnUpgrade.disabled = false;
      btnUpgrade.textContent = access.checkout_label || "Activar plan con Mercado Pago";
    }

    if (!isPaid && !access.checkout_enabled) {
      if (billingHelp) {
        billingHelp.textContent =
          access.checkout_message || "Mercado Pago todavia no esta configurado en esta instalacion.";
        billingHelp.hidden = false;
      }
      setHint(
        expHint,
        access.checkout_message || "Mercado Pago todavia no esta configurado en esta instalacion."
      );
    } else if (billingHelp) {
      if (isPaid && !features.reports) {
      billingHelp.textContent = "Los reportes avanzados estan disponibles en Plan Crecimiento.";
        billingHelp.hidden = false;
      } else if (!isPaid) {
        billingHelp.textContent = "Activa una suscripcion para ampliar capacidad, historial y reportes avanzados.";
        billingHelp.hidden = false;
      } else if (quotaTotal > 0) {
        billingHelp.textContent = `Uso del mes: ${quotaUsed} de ${quotaTotal} PDFs procesados.`;
        billingHelp.hidden = false;
      } else {
        billingHelp.textContent = "";
        billingHelp.hidden = true;
      }
    }

    syncUploadAvailability();
  };

  const loadAccount = async () => {
    const res = await fetch("/api/account-status");
    await fetchOrThrow(res);
    const payload = await res.json();
    renderAccount(payload?.user);
  };

  const startCheckout = async () => {
    if (!btnUpgrade) return;
    if (!accountState?.access?.checkout_enabled) {
      window.location.href = "/planes";
      return;
    }
    btnUpgrade.disabled = true;
    const originalText = btnUpgrade.textContent;
    btnUpgrade.textContent = "Redirigiendo...";
    try {
      const res = await fetch("/api/billing/create-preference", { method: "POST" });
      await fetchOrThrow(res);
      const payload = await res.json();
      if (payload?.init_point) {
        window.location.href = payload.init_point;
        return;
      }
      setHint(expHint, payload?.message || "Tu plan ya esta activo.");
      await loadAccount();
    } catch (e) {
      setHint(expHint, `No pudimos iniciar el cobro: ${String(e?.message || e)}`);
    } finally {
      btnUpgrade.disabled = false;
      btnUpgrade.textContent = originalText;
    }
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
    if (summaryCount) summaryCount.textContent = "Mostrando 0 de 0";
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
    latestSummary = summary || null;

    const items = Array.isArray(summary?.items) ? summary.items : [];
    const csvExportado = Boolean(summary?.totales?.csv_exportado) || csvExportadoLocal;
    if (!items.length) {
      setTableEmpty("Todavia no hay comprobantes en este lote.");
      return;
    }

    const pageSize = Number(summaryPageSize?.value || 10);
    const visibleItems = items.slice(0, pageSize);
    if (summaryCount) {
      summaryCount.textContent = `Mostrando ${visibleItems.length} de ${items.length}`;
    }

    const rows = visibleItems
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
    persistBatchId(currentBatchId);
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
    syncUploadAvailability();
  };

  const buildFormData = (fieldName, files) => {
    const fd = new FormData();
    for (const f of files) fd.append(fieldName, f);

    if (currentBatchId) fd.append("batch_id", currentBatchId);
    if (currentClientId) fd.append("client_id", currentClientId);
    if (processingPeriod?.value) fd.append("period", processingPeriod.value);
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
      if (j?.batch_id) {
        currentBatchId = j.batch_id;
        persistBatchId(currentBatchId);
      }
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

  const buildDownloadUrl = (filename) => {
    const sep = filename.includes("?") ? "&" : "?";
    return `/descargar/${encodeURIComponent(filename)}${sep}t=${Date.now()}`;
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
      a.href = buildDownloadUrl(nombre);
      a.download = nombre;
      document.body.appendChild(a);
      a.click();
      a.remove();
      return;
    }

    await downloadBlobResponse(res, fallbackName);
  };

  const exportIvaSimpleAmbosTxt = async (mode = "unificado") => {
    const fallbackName = `iva_simple_ventas_compras_${mode}.zip`;

    const fd = new FormData();
    if (!currentBatchId) throw new Error("Primero subi PDFs (no hay lote activo).");
    fd.append("batch_id", currentBatchId);
    fd.append("export_mode", mode);

    const res = await fetch("/export-iva-simple-ventas-compras-txt", { method: "POST", body: fd });
    await fetchOrThrow(res);

    const ct = (res.headers.get("content-type") || "").toLowerCase();
    if (ct.includes("application/json")) {
      const j = await res.json().catch(() => null);
      const nombre = extractFilenameFromJson(j);
      if (!nombre) {
        throw new Error(`Export TXT ventas-compras devolvio JSON sin nombre de archivo: ${JSON.stringify(j)}`);
      }
      const a = document.createElement("a");
      a.href = buildDownloadUrl(nombre);
      a.download = nombre;
      document.body.appendChild(a);
      a.click();
      a.remove();
      return;
    }

    await downloadBlobResponse(res, fallbackName);
  };

  const exportComprasGastosCsv = async (mode = "unificado") => {
    const fallbackName = `arca_compras_gastos_${mode}.csv`;

    const fd = new FormData();
    if (!currentBatchId) throw new Error("Primero subi PDFs (no hay lote activo).");
    fd.append("batch_id", currentBatchId);
    fd.append("export_mode", mode);

    const res = await fetch("/export-arca-compras-gastos", { method: "POST", body: fd });
    await fetchOrThrow(res);

    const ct = (res.headers.get("content-type") || "").toLowerCase();
    if (ct.includes("application/json")) {
      const j = await res.json().catch(() => null);
      const nombre = extractFilenameFromJson(j);
      if (!nombre) {
        throw new Error(`Export compras-gastos devolvio JSON sin nombre: ${JSON.stringify(j)}`);
      }
      const a = document.createElement("a");
      a.href = buildDownloadUrl(nombre);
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
    currentBatchId = activeBatchId || null;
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
    if (currentClientId && !processingPeriod?.value) {
      setHint(uploadHint, "Elegi el periodo de trabajo antes de subir PDFs.");
      return;
    }

    setHint(uploadHint, "Subiendo PDFs...");
    try {
      lastOcrErrorCount = 0;
      csvExportadoLocal = false;
      canExport = false;
      setExportButtons(false);
      await uploadInChunks("/subir-pdf", UPLOAD_FIELD, selectedFiles, 10);
      setHint(uploadHint, "PDFs subidos.");
      finishOcrProgress(false);
      setHint(expHint, "Analiza los PDFs para habilitar la descarga de CSV.");
      await loadAccount();
      await refreshBatchSummary();
    } catch (e) {
      setHint(uploadHint, `Error subiendo: ${String(e?.message || e)}`);
      await loadAccount().catch(() => {});
    }
  });

  btnOcr?.addEventListener("click", async () => {
    setHint(ocrHint, "Analizando PDFs...");
    startOcrProgress();
    canExport = false;
    setExportButtons(false);
    setHint(expHint, "Las exportaciones se habilitan cuando termina el analisis.");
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
  btnExportIvaSimpleAmbosTxt?.addEventListener("click", async () => {
    if (!canExport) {
      setHint(expHint, "Primero analiza los PDFs. La descarga se habilita al finalizar.");
      return;
    }
    setHint(expHint, "Generando ZIP TXT ARCA de ventas y compras...");
    try {
      await exportIvaSimpleAmbosTxt("unificado");
      setHint(expHint, "ZIP TXT ARCA de ventas y compras listo (descargando).");
    } catch (e) {
      setHint(expHint, `Error exportando TXT: ${String(e?.message || e)}`);
    }
  });
  btnExportComprasGastosCsv?.addEventListener("click", async () => {
    if (!canExport) {
      setHint(expHint, "Primero analiza los PDFs. La descarga se habilita al finalizar.");
      return;
    }
    setHint(expHint, "Generando CSV ARCA de compras-gastos...");
    try {
      await exportComprasGastosCsv("unificado");
      setHint(expHint, "CSV ARCA de compras-gastos listo (descargando).");
    } catch (e) {
      setHint(expHint, `Error exportando compras-gastos: ${String(e?.message || e)}`);
    }
  });
  btnUpgrade?.addEventListener("click", startCheckout);
  summaryPageSize?.addEventListener("change", () => {
    if (latestSummary) {
      renderBatchSummary(latestSummary);
    }
  });

  enableActions();
  setExportButtons(false);
  setHint(expHint, "Analiza los PDFs para habilitar la descarga de CSV.");
  showBillingFeedback();
  currentBatchId = activeBatchId || null;
  if (processingPeriod && activePeriod && !processingPeriod.value) {
    processingPeriod.value = activePeriod;
  }
  if (currentBatchId) {
    refreshBatchSummary().catch(() => {
      renderLocalSelection();
    });
  } else {
    renderLocalSelection();
  }
  loadAccount().catch((e) => {
    setHint(expHint, `No pudimos cargar tu cuenta: ${String(e?.message || e)}`);
  });
})();
