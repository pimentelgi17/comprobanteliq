(() => {
  const clientContext = document.getElementById("clientContext");
  const filtersForm = document.getElementById("clientDocsFilters");
  const periodSelect = document.getElementById("filterPeriod");
  const buyerInput = document.getElementById("filterBuyer");
  const comprobanteInput = document.getElementById("filterComprobante");
  const clearBtn = document.getElementById("btnClearClientFilters");
  const exportExcelBtn = document.getElementById("btnExportFilteredExcel");
  const feedback = document.getElementById("clientDocsFeedback");
  const tableBody = document.getElementById("clientDocsTableBody");
  const docsCount = document.getElementById("docsCount");
  const pageSizeSelect = document.getElementById("clientDocsPageSize");
  const countLabel = document.getElementById("clientDocsCountLabel");

  const clientId = clientContext?.dataset?.clientId || "";
  if (!clientId || !filtersForm || !tableBody) return;
  let autoPeriodApplied = false;
  let latestItems = [];
  let appliedFilters = {
    period: "",
    buyer: "",
    comprobante_number: "",
  };

  const escapeHtml = (value) =>
    String(value ?? "")
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;")
      .replaceAll("'", "&#39;");

  const humanPeriodLabel = (period) => {
    const raw = String(period || "").trim();
    const match = raw.match(/^(\d{4})-(\d{2})$/);
    if (!match) return raw || "Sin periodo";
    const monthNames = {
      "01": "Enero",
      "02": "Febrero",
      "03": "Marzo",
      "04": "Abril",
      "05": "Mayo",
      "06": "Junio",
      "07": "Julio",
      "08": "Agosto",
      "09": "Septiembre",
      "10": "Octubre",
      "11": "Noviembre",
      "12": "Diciembre",
    };
    return `${monthNames[match[2]] || match[2]} ${match[1]}`;
  };

  const setEmpty = (message) => {
    tableBody.innerHTML = `<tr><td colspan="6" class="table-empty">${escapeHtml(message)}</td></tr>`;
    if (countLabel) countLabel.textContent = "Mostrando 0 de 0";
  };

  const renderPeriods = (periods, selectedValue) => {
    if (!periodSelect) return;
    const options = ['<option value="">Todos</option>']
      .concat(
        (periods || []).map((period) => {
          const selected = period === selectedValue ? " selected" : "";
          return `<option value="${escapeHtml(period)}"${selected}>${escapeHtml(humanPeriodLabel(period))}</option>`;
        })
      )
      .join("");
    periodSelect.innerHTML = options;
  };

  const renderRows = (items) => {
    latestItems = Array.isArray(items) ? items : [];
    if (!Array.isArray(items) || !items.length) {
      setEmpty("No hay comprobantes para los filtros elegidos.");
      return;
    }

    const pageSize = Number(pageSizeSelect?.value || 10);
    const visibleItems = items.slice(0, pageSize);
    if (countLabel) {
      countLabel.textContent = `Mostrando ${visibleItems.length} de ${items.length}`;
    }

    tableBody.innerHTML = items
      .slice(0, pageSize)
      .map(
        (item) => `<tr>
          <td>${escapeHtml(item?.fecha_emision || "-")}</td>
          <td>${escapeHtml(item?.numero_comprobante || "-")}</td>
          <td>${escapeHtml(item?.denominacion_comprador || "-")}</td>
          <td>${escapeHtml(item?.cuit_comprador || "-")}</td>
          <td>${escapeHtml(item?.tipo || "-")}</td>
          <td>${escapeHtml(item?.archivo || "-")}</td>
        </tr>`
      )
      .join("");
  };

  const currentFilters = () => ({
    period: periodSelect?.value || "",
    buyer: buyerInput?.value || "",
    comprobante_number: comprobanteInput?.value || "",
  });

  const downloadResponse = async (res, fallbackName) => {
    const blob = await res.blob();
    const contentDisposition = res.headers.get("content-disposition") || "";
    const match = contentDisposition.match(/filename="?([^"]+)"?/i);
    const filename = match?.[1] || fallbackName;
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  const exportFiltered = async () => {
    const params = new URLSearchParams({ format: "xlsx" });
    const filters = { ...appliedFilters };
    Object.entries(filters).forEach(([key, value]) => {
      if (String(value || "").trim()) params.set(key, String(value).trim());
    });
    const fallbackName = `comprobantes_filtrados.xlsx`;
    if (exportExcelBtn) {
      exportExcelBtn.disabled = true;
      exportExcelBtn.textContent = "Generando...";
    }
    try {
      const res = await fetch(`/api/clientes/${encodeURIComponent(clientId)}/comprobantes/export?${params.toString()}`);
      if (!res.ok) {
        let message = "No pudimos exportar los comprobantes filtrados.";
        try {
          const payload = await res.json();
          message = payload?.detail || message;
        } catch {}
        throw new Error(message);
      }
      await downloadResponse(res, fallbackName);
    } catch (error) {
      if (feedback) feedback.textContent = error?.message || "No pudimos exportar los comprobantes filtrados.";
    } finally {
      if (exportExcelBtn) {
        exportExcelBtn.disabled = false;
        exportExcelBtn.textContent = "Excel";
      }
    }
  };

  const loadClientDocs = async () => {
    const params = new URLSearchParams();
    const filters = currentFilters();
    Object.entries(filters).forEach(([key, value]) => {
      if (String(value || "").trim()) params.set(key, String(value).trim());
    });

    if (feedback) feedback.textContent = "Cargando comprobantes guardados...";
    const res = await fetch(`/api/clientes/${encodeURIComponent(clientId)}/comprobantes?${params.toString()}`);
    if (!res.ok) {
      let message = "No pudimos cargar el historico del cliente.";
      try {
        const payload = await res.json();
        message = payload?.detail || message;
      } catch {}
      throw new Error(message);
    }

    const data = await res.json();
    renderPeriods(data?.available_periods || [], data?.filters?.period || "");
    if (!autoPeriodApplied && !(data?.filters?.period) && (data?.available_periods || []).length > 0 && periodSelect) {
      autoPeriodApplied = true;
      periodSelect.value = data.available_periods[0];
      return await loadClientDocs();
    }
    appliedFilters = {
      period: data?.filters?.period || "",
      buyer: data?.filters?.buyer || "",
      comprobante_number: data?.filters?.comprobante_number || "",
    };
    renderRows(data?.items || []);

    if (docsCount) {
      docsCount.textContent = `${Number(data?.total || 0)} comprobante(s)`;
    }

    if (feedback) {
      feedback.textContent = data?.total
        ? "Historico cargado. Podes cambiar filtros y volver sobre periodos anteriores."
        : "No encontramos comprobantes con esos filtros.";
    }
  };

  filtersForm.addEventListener("submit", async (event) => {
    event.preventDefault();
    try {
      await loadClientDocs();
    } catch (error) {
      setEmpty(error?.message || "No pudimos cargar el historico del cliente.");
      if (feedback) feedback.textContent = error?.message || "No pudimos cargar el historico del cliente.";
      if (docsCount) docsCount.textContent = "Sin datos";
    }
  });

  clearBtn?.addEventListener("click", async () => {
    if (periodSelect) periodSelect.value = "";
    if (buyerInput) buyerInput.value = "";
    if (comprobanteInput) comprobanteInput.value = "";
    try {
      await loadClientDocs();
    } catch (error) {
      setEmpty(error?.message || "No pudimos cargar el historico del cliente.");
      if (feedback) feedback.textContent = error?.message || "No pudimos cargar el historico del cliente.";
      if (docsCount) docsCount.textContent = "Sin datos";
    }
  });

  pageSizeSelect?.addEventListener("change", () => {
    renderRows(latestItems);
  });

  periodSelect?.addEventListener("change", () => {
    loadClientDocs().catch((error) => {
      setEmpty(error?.message || "No pudimos cargar el historico del cliente.");
      if (feedback) feedback.textContent = error?.message || "No pudimos cargar el historico del cliente.";
      if (docsCount) docsCount.textContent = "Sin datos";
    });
  });

  exportExcelBtn?.addEventListener("click", () => {
    exportFiltered();
  });

  loadClientDocs().catch((error) => {
    setEmpty(error?.message || "Todavia no hay comprobantes guardados para este cliente.");
    if (feedback) feedback.textContent = error?.message || "Todavia no hay comprobantes guardados para este cliente.";
    if (docsCount) docsCount.textContent = "Sin datos";
  });
})();
