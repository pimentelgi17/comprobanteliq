(() => {
  const shell = document.querySelector(".reports-shell");
  if (!shell) return;

  const filtersData = JSON.parse(shell.dataset.reportFilters || "{}");
  const selectedData = JSON.parse(shell.dataset.reportSelected || "{}");
  const initialData = JSON.parse(shell.dataset.reportInitial || "{}");

  const clientSelect = document.getElementById("reportClientSelect");
  const periodSelect = document.getElementById("reportPeriodSelect");
  const typeSelect = document.getElementById("reportTypeSelect");
  const btnApply = document.getElementById("btnApplyFilters");
  const btnExportVentasCsv = document.getElementById("btnExportVentasCsv");
  const btnExportVentasTxt = document.getElementById("btnExportVentasTxt");
  const btnExportVentasExcel = document.getElementById("btnExportVentasExcel");
  const btnExportComprasCsv = document.getElementById("btnExportComprasCsv");
  const btnExportComprasTxt = document.getElementById("btnExportComprasTxt");
  const btnExportComprasExcel = document.getElementById("btnExportComprasExcel");
  const btnExportJurisdiccion = document.getElementById("btnExportJurisdiccion");

  const docsCount = document.getElementById("docsCount");
  const docsFilters = document.getElementById("reportDocsFilters");
  const filterPeriod = document.getElementById("filterPeriod");
  const filterBuyer = document.getElementById("filterBuyer");
  const filterComprobante = document.getElementById("filterComprobante");
  const btnExportFilteredExcel = document.getElementById("btnExportFilteredExcel");
  const btnClearClientFilters = document.getElementById("btnClearClientFilters");
  const clientDocsFeedback = document.getElementById("clientDocsFeedback");
  const clientDocsPageSize = document.getElementById("clientDocsPageSize");
  const clientDocsCountLabel = document.getElementById("clientDocsCountLabel");
  const clientDocsTableBody = document.getElementById("clientDocsTableBody");
  const sumComprobantes = document.getElementById("sumComprobantes");
  const sumVentasNetas = document.getElementById("sumVentasNetas");
  const sumVentasIva = document.getElementById("sumVentasIva");
  const sumComprasNetas = document.getElementById("sumComprasNetas");
  const sumComprasIva = document.getElementById("sumComprasIva");
  const sumComprasOtros = document.getElementById("sumComprasOtros");
  const ventasTableBody = document.getElementById("ventasTableBody");
  const comprasTableBody = document.getElementById("comprasTableBody");
  const jurisdiccionTableBody = document.getElementById("jurisdiccionTableBody");
  const ventasSummaryCard = document.getElementById("ventasSummaryCard");
  const comprasSummaryCard = document.getElementById("comprasSummaryCard");
  const ventasSection = document.getElementById("reportes-ventas");
  const comprasSection = document.getElementById("reportes-compras");

  let currentSelection = { ...selectedData };
  let currentDocsItems = [];

  const formatMoney = (value) =>
    new Intl.NumberFormat("es-AR", {
      style: "currency",
      currency: "ARS",
      maximumFractionDigits: 0,
    }).format(Number(value || 0));

  const escapeHtml = (value) =>
    String(value ?? "")
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;")
      .replaceAll("'", "&#39;");

  const periodLabel = (value) => {
    const rawValue =
      typeof value === "string"
        ? value
        : value && typeof value === "object"
          ? value.period_label || value.period_key || ""
          : "";
    const raw = String(rawValue || "");
    return raw.replace(/^(\d{4})-(\d{2})$/, (_, y, m) => {
      const names = {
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
      return `${names[m] || m} ${y}`;
    });
  };

  const clientOptions = Array.isArray(filtersData.clients) ? filtersData.clients : [];

  const renderClientOptions = () => {
    if (!clientSelect) return;
    clientSelect.innerHTML = clientOptions.length
      ? clientOptions
          .map(
            (client) =>
              `<option value="${escapeHtml(client.id)}">${escapeHtml(client.name)}${
                client.cuit ? ` - ${escapeHtml(client.cuit)}` : ""
              }</option>`
          )
          .join("")
      : `<option value="">Sin clientes</option>`;

    clientSelect.value = currentSelection.client_id || clientOptions[0]?.id || "";
  };

  const renderPeriodOptions = () => {
    if (!periodSelect) return;
    const client = clientOptions.find((item) => item.id === clientSelect.value);
    const periods = Array.isArray(client?.periods) ? client.periods : [];
    periodSelect.innerHTML = periods.length
      ? periods
          .map(
            (period) =>
              `<option value="${escapeHtml(period.period_key)}">${escapeHtml(period.period_label)}</option>`
          )
          .join("")
      : `<option value="">Sin periodos</option>`;
    periodSelect.value = currentSelection.period || periods[0]?.period_key || "";
  };

  const setEmptyRow = (tbody, colspan, message) => {
    if (!tbody) return;
    tbody.innerHTML = `<tr><td colspan="${colspan}">${escapeHtml(message)}</td></tr>`;
  };

  const renderSummary = (summary) => {
    if (sumVentasNetas) sumVentasNetas.textContent = formatMoney(summary?.ventas_netas);
    if (sumVentasIva) sumVentasIva.textContent = formatMoney(summary?.ventas_iva);
    if (sumComprasNetas) sumComprasNetas.textContent = formatMoney(summary?.compras_netas);
    if (sumComprasIva) sumComprasIva.textContent = formatMoney(summary?.compras_iva);
    if (sumComprasOtros) sumComprasOtros.textContent = formatMoney(summary?.compras_otros_tributos);
    if (sumComprobantes) {
      const total = Number(summary?.comprobantes_total || 0);
      sumComprobantes.textContent = `${total} comprobante${total === 1 ? "" : "s"}`;
    }
  };

  const renderVentas = (items) => {
    if (!ventasTableBody) return;
    if (!Array.isArray(items) || !items.length) {
      setEmptyRow(ventasTableBody, 6, "No hay ventas para este periodo.");
      return;
    }
    ventasTableBody.innerHTML = items
      .map(
        (item) => `<tr>
          <td>${escapeHtml(item.fecha || "-")}</td>
          <td>${escapeHtml(item.cliente || "-")}</td>
          <td>${escapeHtml(item.tipo_comprobante || "-")}</td>
          <td>${escapeHtml(formatMoney(item.neto))}</td>
          <td>${escapeHtml(formatMoney(item.iva))}</td>
          <td>${escapeHtml(formatMoney(item.total))}</td>
        </tr>`
      )
      .join("");
  };

  const renderCompras = (items) => {
    if (!comprasTableBody) return;
    if (!Array.isArray(items) || !items.length) {
      setEmptyRow(comprasTableBody, 6, "No hay compras o gastos detectados para este periodo.");
      return;
    }
    comprasTableBody.innerHTML = items
      .map(
        (item) => `<tr>
          <td>${escapeHtml(item.fecha || "-")}</td>
          <td>${escapeHtml(item.proveedor || "-")}</td>
          <td>${escapeHtml(item.tipo_comprobante || "-")}</td>
          <td>${escapeHtml(formatMoney(item.neto))}</td>
          <td>${escapeHtml(formatMoney(item.iva))}</td>
          <td>${escapeHtml(formatMoney(item.total))}</td>
        </tr>`
      )
      .join("");
  };

  const renderJurisdiccion = (items) => {
    if (!jurisdiccionTableBody) return;
    if (!Array.isArray(items) || !items.length) {
      setEmptyRow(jurisdiccionTableBody, 4, "No hay rutas con origen y destino para este periodo.");
      return;
    }
    jurisdiccionTableBody.innerHTML = items
      .map(
        (item) => `<tr>
          <td>${escapeHtml(item.origen || "-")}</td>
          <td>${escapeHtml(item.destino || "-")}</td>
          <td>${escapeHtml(formatMoney(item.monto))}</td>
          <td>${escapeHtml(`${Number(item.participacion || 0).toFixed(2)}%`)}</td>
        </tr>`
      )
      .join("");
  };

  const renderDocsPeriods = (periods, selectedPeriod) => {
    if (!filterPeriod) return;
    const options = [`<option value="">Todos</option>`].concat(
      (periods || []).map(
        (period) => {
          const value = typeof period === "string" ? period : (period?.period_key || "");
          return `<option value="${escapeHtml(value)}">${escapeHtml(periodLabel(period))}</option>`;
        }
      )
    );
    filterPeriod.innerHTML = options.join("");
    filterPeriod.value = selectedPeriod || "";
  };

  const renderDocsTable = (items) => {
    if (!clientDocsTableBody) return;
    const pageSize = Number(clientDocsPageSize?.value || 10);
    const visible = items.slice(0, pageSize);
    if (!visible.length) {
      clientDocsTableBody.innerHTML = `<tr><td colspan="6">No hay comprobantes para estos filtros.</td></tr>`;
      if (clientDocsCountLabel) clientDocsCountLabel.textContent = "Mostrando 0 de 0";
      return;
    }
    clientDocsTableBody.innerHTML = visible.map((item) => `<tr>
      <td>${escapeHtml(item.fecha_emision || "-")}</td>
      <td>${escapeHtml(item.numero_comprobante || "-")}</td>
      <td>${escapeHtml(item.denominacion_comprador || "-")}</td>
      <td>${escapeHtml(item.cuit_comprador || "-")}</td>
      <td>${escapeHtml(item.tipo || "-")}</td>
      <td>${escapeHtml(item.archivo || "-")}</td>
    </tr>`).join("");
    if (clientDocsCountLabel) clientDocsCountLabel.textContent = `Mostrando ${visible.length} de ${items.length}`;
  };

  const loadClientDocs = async () => {
    const clientId = currentSelection.client_id;
    if (!clientId) {
      if (clientDocsFeedback) clientDocsFeedback.textContent = "Selecciona un cliente para ver comprobantes guardados.";
      renderDocsTable([]);
      return;
    }
    const params = new URLSearchParams({
      period: filterPeriod?.value || currentSelection.period || "",
      buyer: filterBuyer?.value || "",
      comprobante_number: filterComprobante?.value || "",
    });
    const res = await fetch(`/api/clientes/${clientId}/comprobantes?${params.toString()}`);
    if (!res.ok) {
      let detail = "No pudimos cargar los comprobantes.";
      try {
        const data = await res.json();
        detail = data?.detail || detail;
      } catch {}
      throw new Error(detail);
    }
    const data = await res.json();
    currentDocsItems = Array.isArray(data?.items) ? data.items : [];
    renderDocsPeriods(data?.available_periods || [], filterPeriod?.value || currentSelection.period || "");
    renderDocsTable(currentDocsItems);
    if (docsCount) docsCount.textContent = `${currentDocsItems.length} comprobante(s)`;
    if (clientDocsFeedback) {
      clientDocsFeedback.textContent = currentDocsItems.length
        ? "Historico cargado. Podes cambiar filtros y volver sobre periodos anteriores."
        : "No hay comprobantes para los filtros elegidos.";
    }
  };

  const updateHeader = (selected) => {
    currentSelection = { ...selected };
  };

  const applyTipoVisibility = (tipo) => {
    const onlyVentas = tipo === "ventas";
    const onlyCompras = tipo === "compras";
    if (ventasSummaryCard) ventasSummaryCard.hidden = onlyCompras;
    if (comprasSummaryCard) comprasSummaryCard.hidden = onlyVentas;
    if (ventasSection) ventasSection.hidden = onlyCompras;
    if (comprasSection) comprasSection.hidden = onlyVentas;
  };

  const syncInputs = (selected) => {
    if (clientSelect && selected?.client_id) clientSelect.value = selected.client_id;
    renderPeriodOptions();
    if (periodSelect && selected?.period) periodSelect.value = selected.period;
    if (typeSelect && selected?.tipo) typeSelect.value = selected.tipo;
  };

  const currentFilterParams = () =>
    new URLSearchParams({
      client_id: clientSelect?.value || "",
      period: periodSelect?.value || "",
      tipo: typeSelect?.value || "ambos",
    });

  const fetchDashboard = async () => {
    const params = currentFilterParams();
    const res = await fetch(`/api/reportes/origen-destino?${params.toString()}`);
    if (!res.ok) {
      let detail = "No pudimos cargar los reportes.";
      try {
        const data = await res.json();
        detail = data?.detail || detail;
      } catch {}
      throw new Error(detail);
    }
    const data = await res.json();
    renderSummary(data.summary || {});
    renderVentas(data.ventas_items || []);
    renderCompras(data.compras_items || []);
    renderJurisdiccion(data.origen_destino_items || []);
    updateHeader(data.selected || {});
    syncInputs(data.selected || {});
    applyTipoVisibility((data.selected || {}).tipo || "ambos");
    renderDocsPeriods(data?.filters?.periods || [], (data.selected || {}).period || "");
    if (filterBuyer) filterBuyer.value = "";
    if (filterComprobante) filterComprobante.value = "";
    loadClientDocs().catch((error) => {
      if (clientDocsFeedback) clientDocsFeedback.textContent = error?.message || "No pudimos cargar los comprobantes.";
      renderDocsTable([]);
    });
  };

  clientSelect?.addEventListener("change", () => {
    currentSelection.client_id = clientSelect.value;
    currentSelection.period = "";
    renderPeriodOptions();
  });

  btnApply?.addEventListener("click", () => {
    btnApply.disabled = true;
    btnApply.textContent = "Aplicando...";
    window.location.href = `/reportes?${currentFilterParams().toString()}`;
  });

  const exportVentas = (formato) => {
    const qs = new URLSearchParams({
      client_id: clientSelect?.value || "",
      period: periodSelect?.value || "",
      batch_id: currentSelection.batch_id || "",
      formato,
    });
    window.location.href = `/reportes/ventas/export?${qs.toString()}`;
  };

  const exportCompras = (formato) => {
    const qs = new URLSearchParams({
      client_id: clientSelect?.value || "",
      period: periodSelect?.value || "",
      batch_id: currentSelection.batch_id || "",
      formato,
    });
    window.location.href = `/reportes/compras/export?${qs.toString()}`;
  };

  btnExportVentasCsv?.addEventListener("click", () => exportVentas("csv"));
  btnExportVentasTxt?.addEventListener("click", () => exportVentas("txt"));
  btnExportVentasExcel?.addEventListener("click", () => exportVentas("xlsx"));
  btnExportComprasCsv?.addEventListener("click", () => exportCompras("csv"));
  btnExportComprasTxt?.addEventListener("click", () => exportCompras("txt"));
  btnExportComprasExcel?.addEventListener("click", () => exportCompras("xlsx"));

  btnExportJurisdiccion?.addEventListener("click", () => {
    const qs = new URLSearchParams({
      client_id: clientSelect?.value || "",
      period: periodSelect?.value || "",
      batch_id: currentSelection.batch_id || "",
      formato: "xlsx",
    });
    window.location.href = `/reportes/origen-destino/export?${qs.toString()}`;
  });

  docsFilters?.addEventListener("submit", (event) => {
    event.preventDefault();
    loadClientDocs().catch((error) => {
      if (clientDocsFeedback) clientDocsFeedback.textContent = error?.message || "No pudimos cargar los comprobantes.";
      renderDocsTable([]);
    });
  });

  btnClearClientFilters?.addEventListener("click", () => {
    if (filterBuyer) filterBuyer.value = "";
    if (filterComprobante) filterComprobante.value = "";
    if (filterPeriod) filterPeriod.value = currentSelection.period || "";
    loadClientDocs().catch((error) => {
      if (clientDocsFeedback) clientDocsFeedback.textContent = error?.message || "No pudimos cargar los comprobantes.";
      renderDocsTable([]);
    });
  });

  btnExportFilteredExcel?.addEventListener("click", () => {
    const clientId = currentSelection.client_id;
    if (!clientId) return;
    const qs = new URLSearchParams({
      format: "xlsx",
      period: filterPeriod?.value || currentSelection.period || "",
      buyer: filterBuyer?.value || "",
      comprobante_number: filterComprobante?.value || "",
    });
    window.location.href = `/api/clientes/${clientId}/comprobantes/export?${qs.toString()}`;
  });

  clientDocsPageSize?.addEventListener("change", () => renderDocsTable(currentDocsItems));

  renderClientOptions();
  renderPeriodOptions();
  if (typeSelect) typeSelect.value = currentSelection.tipo || "ambos";
  applyTipoVisibility(currentSelection.tipo || "ambos");

  if (initialData && typeof initialData === "object") {
    renderSummary(initialData.summary || {});
    renderVentas(initialData.ventas_items || []);
    renderCompras(initialData.compras_items || []);
    renderJurisdiccion(initialData.origen_destino_items || []);
    updateHeader(initialData.selected || currentSelection);
    syncInputs(initialData.selected || currentSelection);
    applyTipoVisibility((initialData.selected || {}).tipo || currentSelection.tipo || "ambos");
    renderDocsPeriods(initialData?.filters?.periods || [], (initialData.selected || {}).period || currentSelection.period || "");
  }

  fetchDashboard().catch((error) => {
    if (clientDocsFeedback) {
      clientDocsFeedback.textContent = error?.message || "No pudimos cargar los reportes.";
    }
  });
})();

