/**
 * app.js
 * Controlador visual del Dashboard — Taller Veracruz (MXVZTA04).
 * Gráficas ECharts con renderer 'svg' para descarga directa en SVG y EPS.
 */
(function () {
  "use strict";

  const SUMMARY = window.TALLER_SUMMARY;
  if (!SUMMARY) {
    const meta = document.getElementById("hdr-meta");
    if (meta) meta.textContent = "Sin datos cargados.";
    return;
  }

  const state = {
    monthKey: SUMMARY.default_month,
    brandFilter: "ALL",
    fanBrand: "TOTAL TALLER",
    teperExpanded: false,
    mobCpShowTable: false,
    warrantyMode: "NO_TIRES",
    warrantySearch: "",
    catalogSearch: "",
    paretoMode: "PARTS",
    topUnitsBrand: "ADO",
    activeTab: "tab-costo-primo",
    rawSource: "RR",
    rawTior: "ALL",
    rawGmec: "ALL",
    rawBus: "",
    rawSearch: "",
    rawSign: "ALL",
    rawPage: 1,
    rawPageSize: 100,
    rawFilteredCache: [],
  };

  const charts = {};

  const RR_HEADERS = [
    "Autobús", "Región", "Marca", "Tipo", "Modelo", "Kms Actual", "Kms Acumulado",
    "Artículo", "Descripción", "Fecha", "Folio", "Cantidad", "Doc", "Precio",
    "Importe", "Gpo.Autonomo", "TiOr", "Gpo Mec"
  ];
  const TE_HEADERS = [
    "Autobús", "Región", "Cód.Marca", "Marca", "Clase Servicio", "Tipo", "Modelo",
    "Docto.", "T.Doc", "Clave Reparac.", "Descripción", "Proveedor", "Fecha", "Importe"
  ];
  const BUDGET_TIORS = new Set(["WR", "W2", "WG", "WL", "WE", "WN", "WM", "WI"]);

  function fmtMXN(val) {
    const n = Number(val || 0);
    return (n < 0 ? "-$" : "$") + Math.abs(n).toLocaleString("es-MX", {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    });
  }

  function fmtMXN0(val) {
    const n = Number(val || 0);
    return (n < 0 ? "-$" : "$") + Math.abs(Math.round(n)).toLocaleString("es-MX");
  }

  function fmtShortK(val) {
    const n = Number(val || 0);
    if (Math.abs(n) >= 1000000) return "$" + (n / 1000000).toFixed(2) + "M";
    if (Math.abs(n) >= 1000) return "$" + (n / 1000).toFixed(0) + "k";
    return "$" + Math.round(n);
  }

  function fmtPct(ratio) {
    const n = Number(ratio || 0) * 100;
    return (n >= 0 ? "+" : "") + n.toFixed(1) + "%";
  }

  function fmtPctPlain(ratio) {
    return (Number(ratio || 0) * 100).toFixed(1) + "%";
  }

  function shortBrandLabel(name) {
    return String(name || "")
      .replace(" (DIRECTO)", " DIE")
      .replace(" (INTERMEDIO)", " INT")
      .replace(" AEROPUERTO", "");
  }

  function getChart(id) {
    if (!charts[id]) {
      const dom = document.getElementById(id);
      if (!dom) return null;
      charts[id] = window.echarts.init(dom, null, { renderer: "svg" });
    }
    return charts[id];
  }

  function resizeAllCharts() {
    Object.keys(charts).forEach(function (k) {
      if (charts[k]) {
        try { charts[k].resize(); } catch (e) {}
      }
    });
  }

  window.addEventListener("resize", resizeAllCharts);

  function getCurrentMonthData() {
    return SUMMARY.months[state.monthKey] || SUMMARY.months[SUMMARY.default_month];
  }

  function matchesBrandFilter(marcaStr) {
    if (state.brandFilter === "ALL") return true;
    const m = String(marcaStr || "").toUpperCase();
    if (state.brandFilter === "TEPER") return m.startsWith("TEPER");
    return m === state.brandFilter;
  }

  function renderKpiCards(containerId, cards) {
    const el = document.getElementById(containerId);
    if (!el) return;
    el.innerHTML = cards.map(function (k) {
      return (
        '<div class="kpi-card ' + k.cls + '">' +
        '<div class="kpi-label">' + k.label + "</div>" +
        '<div class="kpi-value">' + k.val + "</div>" +
        '<div class="kpi-sub">' + k.sub + "</div>" +
        "</div>"
      );
    }).join("");
  }

  function varCell(val) {
    const cls = val > 0.01 ? "pos-var" : (val < -0.01 ? "neg-var" : "");
    return '<td class="num ' + cls + '">' + fmtMXN(val) + "</td>";
  }

  function pctCell(val) {
    const cls = val > 0.001 ? "pos-var" : (val < -0.001 ? "neg-var" : "");
    return '<td class="num ' + cls + '">' + fmtPct(val) + "</td>";
  }

  // ===================== CONTROLES GLOBALES =====================
  function initHeader() {
    const selMonth = document.getElementById("sel-month");
    selMonth.innerHTML = "";
    SUMMARY.available_months.forEach(function (m) {
      const opt = document.createElement("option");
      opt.value = m.key;
      opt.textContent = m.label;
      if (m.key === state.monthKey) opt.selected = true;
      selMonth.appendChild(opt);
    });

    const dlRr = document.getElementById("lnk-dl-rr");
    if (dlRr) {
      dlRr.href = "#";
      dlRr.removeAttribute("download");
      dlRr.textContent = "Refacciones " + SUMMARY.active_year + " (.xlsx)";
      dlRr.addEventListener("click", function (ev) {
        ev.preventDefault();
        const origTxt = dlRr.textContent;
        dlRr.textContent = "Generando Excel " + SUMMARY.active_year + "...";
        const mKeys = (SUMMARY.available_months || []).map(function (x) { return x.key; }).slice().sort().reverse();
        let idx = 0;
        const allRows = [];
        function loadNext() {
          if (idx >= mKeys.length) {
            window.TallerExport.exportSheetsToExcel(
              [{ name: String(SUMMARY.active_year), headers: RR_HEADERS, rows: allRows }],
              "ReporteRefacciones_Veracruz_" + SUMMARY.active_year
            );
            dlRr.textContent = origTxt;
            return;
          }
          const mk = mKeys[idx++];
          ensureRawChunkLoaded(mk, function () {
            const ch = (window.TALLER_RAW_CHUNKS || {})[mk];
            if (ch && ch.rr) {
              for (let r = 0; r < ch.rr.length; r++) allRows.push(ch.rr[r]);
            }
            loadNext();
          });
        }
        loadNext();
      });
    }

    selMonth.addEventListener("change", function () {
      state.monthKey = selMonth.value;
      state.rawPage = 1;
      renderAll();
    });

    const selBrand = document.getElementById("sel-brand");
    selBrand.addEventListener("change", function () {
      state.brandFilter = selBrand.value;
      if (state.brandFilter !== "ALL") {
        state.fanBrand = state.brandFilter;
        document.getElementById("sel-fan-brand").value = state.fanBrand;
        state.topUnitsBrand = state.brandFilter;
        const selTu = document.getElementById("sel-top-units-brand");
        if (selTu) selTu.value = state.topUnitsBrand;
      } else {
        state.fanBrand = "TOTAL TALLER";
        document.getElementById("sel-fan-brand").value = "TOTAL TALLER";
      }
      state.rawPage = 1;
      renderAll();
    });

    document.getElementById("sel-fan-brand").addEventListener("change", function (ev) {
      state.fanBrand = ev.target.value;
      renderFanChart(getCurrentMonthData());
    });

    function activateTab(target) {
      document.querySelectorAll(".tab-btn, .dock-item").forEach(function (b) {
        if (b.getAttribute("data-tab") === target) b.classList.add("active");
        else b.classList.remove("active");
      });
      document.querySelectorAll(".tab-panel").forEach(function (p) { p.classList.remove("active"); });
      state.activeTab = target;
      const panel = document.getElementById(target);
      if (panel) panel.classList.add("active");
      if (window.innerWidth <= 880) {
        window.scrollTo({ top: 0, behavior: "smooth" });
      }
      setTimeout(function () {
        renderActiveTabCharts();
        resizeAllCharts();
      }, 45);
      if (target === "tab-reportes-base") {
        ensureRawChunkLoaded(state.monthKey, renderRawExplorer);
      }
    }

    document.querySelectorAll(".tab-btn, .dock-item").forEach(function (btn) {
      btn.addEventListener("click", function () {
        activateTab(btn.getAttribute("data-tab"));
      });
    });

    document.querySelectorAll(".btn-vector, .chip-vector").forEach(function (btn) {
      btn.addEventListener("click", function () {
        const cid = btn.getAttribute("data-chart");
        const fmt = btn.getAttribute("data-fmt");
        const inst = charts[cid];
        const mLabel = getCurrentMonthData().label;
        const fname = cid + "_" + mLabel;
        if (fmt === "svg") {
          window.TallerExport.downloadChartSVG(inst, cid, fname);
        } else {
          window.TallerExport.downloadChartEPS(inst, cid, fname);
        }
      });
    });

    document.getElementById("sel-warranty-mode").addEventListener("change", function (e) {
      state.warrantyMode = e.target.value;
      renderTabGarantias(getCurrentMonthData());
    });
    document.getElementById("inp-warranty-search").addEventListener("input", function (e) {
      state.warrantySearch = e.target.value.trim().toUpperCase();
      renderWarrantiesTable(getCurrentMonthData());
    });
    document.getElementById("inp-catalog-search").addEventListener("input", function (e) {
      state.catalogSearch = e.target.value.trim().toUpperCase();
      renderExpensiveCatalogTable(getCurrentMonthData());
    });

    document.getElementById("sel-pareto-mode").addEventListener("change", function (e) {
      state.paretoMode = e.target.value;
      renderParetoSection(getCurrentMonthData());
    });
    const selTopBrand = document.getElementById("sel-top-units-brand");
    if (selTopBrand) {
      selTopBrand.addEventListener("change", function (e) {
        state.topUnitsBrand = e.target.value;
        renderTopUnitsByBrandSection(getCurrentMonthData());
      });
    }

    document.getElementById("sim-buses").addEventListener("input", updatePreventiveSimulator);
    const simBrandEl = document.getElementById("sim-brand");
    if (simBrandEl) {
      simBrandEl.addEventListener("change", updatePreventiveSimulator);
    }

    ["raw-source", "raw-tior", "raw-gmec", "raw-sign"].forEach(function (id) {
      document.getElementById(id).addEventListener("change", function () {
        state.rawSource = document.getElementById("raw-source").value;
        state.rawTior = document.getElementById("raw-tior").value;
        state.rawGmec = document.getElementById("raw-gmec").value;
        state.rawSign = document.getElementById("raw-sign").value;
        state.rawPage = 1;
        ensureRawChunkLoaded(state.monthKey, renderRawExplorer);
      });
    });
    ["raw-bus", "raw-search"].forEach(function (id) {
      document.getElementById(id).addEventListener("input", function () {
        state.rawBus = document.getElementById("raw-bus").value.trim().toUpperCase();
        state.rawSearch = document.getElementById("raw-search").value.trim().toUpperCase();
        state.rawPage = 1;
        ensureRawChunkLoaded(state.monthKey, renderRawExplorer);
      });
    });
    document.getElementById("btn-raw-clear").addEventListener("click", function () {
      document.getElementById("raw-tior").value = "ALL";
      document.getElementById("raw-gmec").value = "ALL";
      document.getElementById("raw-sign").value = "ALL";
      document.getElementById("raw-bus").value = "";
      document.getElementById("raw-search").value = "";
      state.rawTior = "ALL"; state.rawGmec = "ALL"; state.rawSign = "ALL";
      state.rawBus = ""; state.rawSearch = ""; state.rawPage = 1;
      renderRawExplorer();
    });
    document.getElementById("btn-raw-prev").addEventListener("click", function () {
      if (state.rawPage > 1) { state.rawPage--; renderRawTablePage(); }
    });
    document.getElementById("btn-raw-next").addEventListener("click", function () {
      const maxP = Math.max(1, Math.ceil(state.rawFilteredCache.length / state.rawPageSize));
      if (state.rawPage < maxP) { state.rawPage++; renderRawTablePage(); }
    });

    const btnToggleCpView = document.getElementById("btn-toggle-cp-view");
    if (btnToggleCpView) {
      btnToggleCpView.addEventListener("click", function () {
        state.mobCpShowTable = !state.mobCpShowTable;
        const cardsBox = document.getElementById("mob-cp-cards");
        const tblWrap = document.getElementById("wrap-cp-table");
        if (state.mobCpShowTable) {
          cardsBox.classList.add("hidden-mob");
          tblWrap.classList.add("force-show-mob");
          btnToggleCpView.textContent = "Ver tarjetas";
        } else {
          cardsBox.classList.remove("hidden-mob");
          tblWrap.classList.remove("force-show-mob");
          btnToggleCpView.textContent = "Ver tabla completa";
        }
      });
    }

    bindExcelExports();
  }

  // ===================== 1. COSTO PRIMO =====================
  function renderTabCostoPrimo(m) {
    document.getElementById("hdr-meta").textContent =
      "Corte al " + m.cutoff_date + " · Día " + m.s2_day + " de " + m.s3_days_in_month;

    const targetRow =
      m.brands_table.find(function (b) { return b.marca === (state.brandFilter === "ALL" ? "TOTAL TALLER" : state.brandFilter); }) ||
      m.brands_table[m.brands_table.length - 1];
    const fc = targetRow.forecast;

    renderKpiCards("kpi-costo-primo", [
      {
        cls: targetRow.tot_var_dia > 0 ? "crimson" : "emerald",
        label: "Costo Primo (" + targetRow.marca + ")",
        val: fmtMXN0(targetRow.tot_real),
        sub: "Presupuesto mes: " + fmtMXN0(targetRow.tot_ptto),
      },
      {
        cls: targetRow.ref_var_dia > 0 ? "amber" : "emerald",
        label: "Refacciones (Día " + m.s2_day + "/" + m.s3_days_in_month + ")",
        val: fmtMXN0(targetRow.ref_real),
        sub: "Meta al día: " + fmtMXN0(targetRow.ref_ptto_dia) + " (" + fmtPctPlain(targetRow.ref_ejercido_pct) + " del mes)",
      },
      {
        cls: targetRow.te_real > targetRow.te_ptto && targetRow.te_ptto > 0 ? "crimson" : "navy",
        label: "Taller Externo",
        val: fmtMXN0(targetRow.te_real),
        sub: "Presupuesto mes: " + fmtMXN0(targetRow.te_ptto),
      },
      {
        cls: fc.expected_close > targetRow.ref_ptto && targetRow.ref_ptto > 0 ? "crimson" : "emerald",
        label: "Cierre Estimado Refacciones",
        val: fmtMXN0(fc.expected_close),
        sub: "Disponible: " + fmtMXN0(fc.daily_allowance_left) + " / día restante",
      },
    ]);

    document.getElementById("cp-table-title").textContent =
      "Costo Primo por Marca — " + m.label;
    renderMobileCostoPrimoCards(m);
    renderCostoPrimoTable(m);
    renderForecastTable(m);

    if (state.activeTab === "tab-costo-primo") {
      renderCpBrandsChart(m);
      renderFanChart(m);
      renderAnnualBudgetChart();
    }
  }

  function renderMobileCostoPrimoCards(m) {
    const box = document.getElementById("mob-cp-cards");
    if (!box) return;
    const idealPct = Math.min(100, (m.s2_day / m.s3_days_in_month) * 100);
    const ordered = [m.brands_table[m.brands_table.length - 1]].concat(
      m.brands_table.slice(0, m.brands_table.length - 1)
    );

    box.innerHTML = ordered.map(function (b) {
      if (b.marca !== "TOTAL TALLER" && !matchesBrandFilter(b.marca)) return "";
      const isTot = b.marca === "TOTAL TALLER";
      const usedPct = b.tot_ptto > 0 ? Math.min(100, Math.max(0, (b.tot_real / b.tot_ptto) * 100)) : 0;
      const refUsedPct = b.ref_ptto > 0 ? (b.ref_real / b.ref_ptto) * 100 : 0;
      const barColor = refUsedPct > 100 ? "#da291c" : (refUsedPct > idealPct + 8 ? "#d97706" : "#0d9488");
      const statusPill = refUsedPct > 100
        ? '<span class="pill pill-risk">Rebasó</span>'
        : (refUsedPct > idealPct + 8
            ? '<span class="pill pill-watch">Cuidar ritmo</span>'
            : '<span class="pill pill-safe">En margen</span>');

      let routesHtml = "";
      if (b.is_expandable_teper && m.teper_routes) {
        routesHtml = '<div style="margin-top:8px;padding-top:6px;border-top:1px solid #e8e3ee;">' +
          '<strong style="color:#5f2167;">Rutas TEPER:</strong>' +
          m.teper_routes.map(function (rt) {
            return '<div style="display:flex;justify-content:space-between;padding:3px 0;">' +
              '<span>' + rt.ruta.replace("TEPER ", "") + '</span>' +
              '<strong>' + fmtMXN0(rt.tot_real) + ' / ' + fmtMXN0(rt.tot_ptto) + '</strong></div>';
          }).join("") +
          "</div>";
      }

      return (
        '<div class="mob-brand-card' + (isTot ? " is-total" : "") + '" onclick="this.classList.toggle(\'open\')">' +
          '<div class="mob-bc-top">' +
            '<div class="mob-bc-name">' + b.marca + " " + statusPill + "</div>" +
            '<div class="mob-bc-amount">' + fmtMXN0(b.tot_real) + "</div>" +
          "</div>" +
          '<div class="mob-bc-sub">' +
            '<span>Presupuesto: ' + fmtMXN0(b.tot_ptto) + '</span>' +
            '<span>' + usedPct.toFixed(0) + '% ejercido</span>' +
          "</div>" +
          '<div class="mob-prog-track">' +
            '<div class="mob-prog-fill" style="width:' + usedPct.toFixed(1) + '%;background:' + barColor + ';"></div>' +
            '<div class="mob-prog-marker" style="left:' + idealPct.toFixed(1) + '%;"></div>' +
          "</div>" +
          '<div class="mob-bc-mini-grid">' +
            '<div><span>Refacciones</span><strong>' + fmtMXN0(b.ref_real) + '</strong></div>' +
            '<div><span>Taller Ext.</span><strong>' + fmtMXN0(b.te_real) + '</strong></div>' +
            '<div><span>Disp./Día</span><strong>' + fmtMXN0(b.forecast.daily_allowance_left) + '</strong></div>' +
          "</div>" +
          '<div class="mob-bc-drawer">' +
            '<div style="display:flex;justify-content:space-between;padding:2px 0;"><span>Refacciones (Real / Ptto):</span><strong>' + fmtMXN0(b.ref_real) + ' / ' + fmtMXN0(b.ref_ptto) + '</strong></div>' +
            '<div style="display:flex;justify-content:space-between;padding:2px 0;"><span>Taller Externo (Real / Ptto):</span><strong>' + fmtMXN0(b.te_real) + ' / ' + fmtMXN0(b.te_ptto) + '</strong></div>' +
            '<div style="display:flex;justify-content:space-between;padding:2px 0;"><span>Mantto. Mayor (Real / Ptto):</span><strong>' + fmtMXN0(b.mm_real) + ' / ' + fmtMXN0(b.mm_ptto) + '</strong></div>' +
            '<div style="display:flex;justify-content:space-between;padding:2px 0;"><span>Cierre Est. Refacciones:</span><strong>' + fmtMXN0(b.forecast.expected_close) + '</strong></div>' +
            routesHtml +
          "</div>" +
        "</div>"
      );
    }).join("");
  }

  function renderCostoPrimoTable(m) {
    let html =
      "<thead>" +
      "<tr>" +
      '<th rowspan="2">MARCA</th>' +
      '<th colspan="4" class="group-th">Refacciones</th>' +
      '<th colspan="4" class="group-th">Taller Externo</th>' +
      '<th colspan="4" class="group-th">Mantenimiento Mayor</th>' +
      '<th colspan="4" class="group-th">Total Costo Primo</th>' +
      "</tr>" +
      "<tr>" +
      '<th class="num">Ptto.</th><th class="num">Real</th><th class="num">Var.</th><th class="num">%</th>' +
      '<th class="num">Ptto.</th><th class="num">Real</th><th class="num">Var.</th><th class="num">%</th>' +
      '<th class="num">Ptto.</th><th class="num">Real</th><th class="num">Var.</th><th class="num">%</th>' +
      '<th class="num">Ptto.</th><th class="num">Real</th><th class="num">Var.</th><th class="num">%</th>' +
      "</tr></thead><tbody>";

    m.brands_table.forEach(function (b) {
      const isTot = b.marca === "TOTAL TALLER";
      const trCls = isTot ? ' class="total-row"' : "";
      let brandCell = b.marca;
      if (b.is_expandable_teper) {
        const sign = state.teperExpanded ? "−" : "+";
        brandCell = '<button class="expand-btn" id="btn-toggle-teper">[' + sign + "]</button><strong>TEPER</strong>";
      }
      html +=
        "<tr" + trCls + ">" +
        "<td>" + brandCell + "</td>" +
        '<td class="num">' + fmtMXN0(b.ref_ptto) + '</td><td class="num"><strong>' + fmtMXN0(b.ref_real) + "</strong></td>" + varCell(b.ref_var) + pctCell(b.ref_pct) +
        '<td class="num">' + fmtMXN0(b.te_ptto) + '</td><td class="num">' + fmtMXN0(b.te_real) + "</td>" + varCell(b.te_var) + pctCell(b.te_pct) +
        '<td class="num">' + fmtMXN0(b.mm_ptto) + '</td><td class="num">' + fmtMXN0(b.mm_real) + "</td>" + varCell(b.mm_var) + pctCell(b.mm_pct) +
        '<td class="num">' + fmtMXN0(b.tot_ptto) + '</td><td class="num"><strong>' + fmtMXN0(b.tot_real) + "</strong></td>" + varCell(b.tot_var) + pctCell(b.tot_pct) +
        "</tr>";

      if (b.is_expandable_teper && state.teperExpanded && m.teper_routes) {
        m.teper_routes.forEach(function (rt) {
          const uTxt = rt.unidades > 0 ? " (" + rt.unidades + " u.)" : "";
          html +=
            '<tr class="subroute-row">' +
            '<td style="padding-left:26px;">↳ ' + rt.ruta + uTxt + "</td>" +
            '<td class="num">' + fmtMXN0(rt.ref_ptto) + '</td><td class="num">' + fmtMXN0(rt.ref_real) + "</td>" + varCell(rt.ref_var) + pctCell(rt.ref_pct) +
            '<td class="num">' + fmtMXN0(rt.te_ptto) + '</td><td class="num">' + fmtMXN0(rt.te_real) + "</td>" + varCell(rt.te_var) + pctCell(rt.te_pct) +
            '<td class="num">' + fmtMXN0(rt.mm_ptto) + '</td><td class="num">' + fmtMXN0(rt.mm_real) + "</td>" + varCell(rt.mm_var) + pctCell(rt.mm_pct) +
            '<td class="num">' + fmtMXN0(rt.tot_ptto) + '</td><td class="num">' + fmtMXN0(rt.tot_real) + "</td>" + varCell(rt.tot_var) + pctCell(rt.tot_pct) +
            "</tr>";
        });
      }
    });
    html += "</tbody>";
    document.getElementById("tbl-costo-primo").innerHTML = html;

    const btnToggle = document.getElementById("btn-toggle-teper");
    if (btnToggle) {
      btnToggle.addEventListener("click", function () {
        state.teperExpanded = !state.teperExpanded;
        renderCostoPrimoTable(m);
      });
    }
  }

  function renderForecastTable(m) {
    let html =
      "<thead><tr>" +
      "<th>MARCA</th>" +
      '<th class="num">Meta al Día</th>' +
      '<th class="num">Real al Día</th>' +
      '<th class="num">Cierre Est.</th>' +
      '<th class="num">Disponible / Día</th>' +
      '<th class="center">Estatus</th>' +
      "</tr></thead><tbody>";

    m.brands_table.forEach(function (b) {
      const fc = b.forecast;
      const isTot = b.marca === "TOTAL TALLER";
      let pill = '<span class="pill pill-safe">En margen</span>';
      if (b.ref_real > b.ref_ptto && b.ref_ptto > 0) {
        pill = '<span class="pill pill-risk">Rebasó</span>';
      } else if (fc.expected_close > b.ref_ptto && b.ref_ptto > 0) {
        pill = '<span class="pill pill-watch">Cuidar ritmo</span>';
      }

      html +=
        "<tr" + (isTot ? ' class="total-row"' : "") + ">" +
        "<td>" + b.marca + "</td>" +
        '<td class="num">' + fmtMXN0(b.ref_ptto_dia) + "</td>" +
        '<td class="num"><strong>' + fmtMXN0(b.ref_real) + "</strong></td>" +
        '<td class="num">' + fmtMXN0(fc.expected_close) + "</td>" +
        '<td class="num"><strong>' + fmtMXN0(fc.daily_allowance_left) + "</strong></td>" +
        '<td class="center">' + pill + "</td>" +
        "</tr>";
    });
    html += "</tbody>";
    document.getElementById("tbl-forecast").innerHTML = html;
  }

  function renderFanChart(m) {
    const chart = getChart("chart-fan");
    if (!chart) return;
    const row =
      m.brands_table.find(function (b) { return b.marca === state.fanBrand; }) ||
      m.brands_table[m.brands_table.length - 1];
    const fc = row.forecast;
    const seriesData = fc.fan_chart || [];

    if (!seriesData.length) {
      chart.clear();
      chart.setOption({
        animation: false,
        tooltip: { trigger: "axis" },
        grid: { left: 68, right: 24, top: 26, bottom: 36 },
        xAxis: { type: "category", data: ["Presupuesto Mes", "Gasto Real"] },
        yAxis: { type: "value", axisLabel: { formatter: function (v) { return fmtShortK(v); } } },
        series: [{
          type: "bar",
          barWidth: 64,
          label: { show: true, position: "top", formatter: function (p) { return fmtShortK(p.value); } },
          data: [
            { value: row.ref_ptto, itemStyle: { color: "#b8aec4", borderRadius: [6, 6, 0, 0] } },
            { value: row.ref_real, itemStyle: { color: row.ref_real > row.ref_ptto ? "#da291c" : "#0d9488", borderRadius: [6, 6, 0, 0] } },
          ],
        }],
      }, true);
      return;
    }

    const days = seriesData.map(function (d) { return "D" + d.day; });
    const realCum = seriesData.map(function (d) { return d.real_cum; });
    const pttoCum = seriesData.map(function (d) { return d.ptto_cum; });
    const projMean = seriesData.map(function (d) { return d.proj_mean; });

    chart.setOption({
      animation: false,
      tooltip: {
        trigger: "axis",
        formatter: function (params) {
          let s = "<strong>" + params[0].axisValue + "</strong><br/>";
          params.forEach(function (p) {
            if (p.value !== null && p.value !== undefined) {
              s += p.marker + " " + p.seriesName + ": <strong>" + fmtMXN0(p.value) + "</strong><br/>";
            }
          });
          return s;
        },
      },
      legend: {
        bottom: 0,
        data: ["Gasto Real", "Meta Ideal", "Tendencia Cierre"],
      },
      grid: { left: 64, right: 20, top: 20, bottom: 48 },
      xAxis: { type: "category", data: days, axisLabel: { fontSize: 10.5 } },
      yAxis: {
        type: "value",
        axisLabel: { fontSize: 11, formatter: function (v) { return fmtShortK(v); } },
      },
      series: [
        {
          name: "Meta Ideal",
          type: "line",
          symbol: "none",
          lineStyle: { type: "dashed", width: 2, color: "#0d9488" },
          itemStyle: { color: "#0d9488" },
          data: pttoCum,
        },
        {
          name: "Gasto Real",
          type: "line",
          symbolSize: 5,
          lineStyle: { width: 3, color: "#5f2167" },
          itemStyle: { color: "#5f2167" },
          areaStyle: { color: "rgba(95, 33, 103, 0.08)" },
          data: realCum,
        },
        {
          name: "Tendencia Cierre",
          type: "line",
          symbolSize: 4,
          lineStyle: { type: "dotted", width: 2.5, color: "#da291c" },
          itemStyle: { color: "#da291c" },
          data: projMean,
        },
      ],
    }, true);
  }

  function renderCpBrandsChart(m) {
    const chart = getChart("chart-cp-brands");
    if (!chart) return;
    const rows = m.brands_table.filter(function (b) { return b.marca !== "TOTAL TALLER"; });
    const labels = rows.map(function (r) { return shortBrandLabel(r.marca); });

    chart.setOption({
      animation: false,
      tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
      legend: { bottom: 0, data: ["Presupuesto Costo Primo", "Real al Corte"] },
      grid: { left: 64, right: 18, top: 22, bottom: 48 },
      xAxis: { type: "category", data: labels, axisLabel: { fontSize: 10.5, rotate: 16 } },
      yAxis: {
        type: "value",
        axisLabel: { fontSize: 11, formatter: function (v) { return fmtShortK(v); } },
      },
      series: [
        {
          name: "Presupuesto Costo Primo",
          type: "bar",
          barMaxWidth: 26,
          itemStyle: { color: "#cbc2d6", borderRadius: [4, 4, 0, 0] },
          data: rows.map(function (r) { return r.tot_ptto; }),
        },
        {
          name: "Real al Corte",
          type: "bar",
          barMaxWidth: 26,
          itemStyle: { color: "#5f2167", borderRadius: [4, 4, 0, 0] },
          data: rows.map(function (r) { return r.tot_real; }),
        },
      ],
    }, true);
  }

  function renderAnnualBudgetChart() {
    const chAnn = getChart("chart-annual-budget");
    if (!chAnn) return;
    const ac = SUMMARY.annual_comparison || [];
    chAnn.setOption({
      animation: false,
      tooltip: { trigger: "axis" },
      legend: { bottom: 0, data: ["Presupuesto Refacciones", "Real Refacciones"] },
      grid: { left: 66, right: 20, top: 22, bottom: 44 },
      xAxis: { type: "category", data: ac.map(function (x) { return x.label; }) },
      yAxis: { type: "value", axisLabel: { formatter: function (v) { return fmtShortK(v); } } },
      series: [
        {
          name: "Real Refacciones",
          type: "bar",
          barMaxWidth: 32,
          itemStyle: { color: "#5f2167", borderRadius: [5, 5, 0, 0] },
          data: ac.map(function (x) { return x.ref_real; }),
        },
        {
          name: "Presupuesto Refacciones",
          type: "line",
          symbolSize: 7,
          lineStyle: { width: 2.5, type: "dashed", color: "#0d9488" },
          itemStyle: { color: "#0d9488" },
          data: ac.map(function (x) { return x.ref_ptto; }),
        },
      ],
    }, true);
  }

  // ===================== 2. PREVENTIVOS (WM) =====================
  function renderTabPreventivos(m) {
    const p = m.preventive_And_rubros;
    const wmRows = p.wm_by_brand || [];
    const targetBrandKey = state.brandFilter === "ALL" ? "TOTAL TALLER" : state.brandFilter;
    const selRow =
      wmRows.find(function (r) { return r.marca === targetBrandKey; }) ||
      wmRows[wmRows.length - 1] ||
      { marca: "TOTAL TALLER", unidades_wm: 0, unidades_mes_ant: 0, promedio_mensual_unidades: 0, gasto_wm: 0, gasto_mes_ant: 0, promedio_mensual_gasto: 0, costo_prom_unidad: 0, costo_prom_hist_unidad: 0 };

    renderKpiCards("kpi-preventivos", [
      {
        cls: "emerald",
        label: "Unidades con WM (" + selRow.marca + ")",
        val: selRow.unidades_wm + " unidades",
        sub: "Mes anterior: " + (selRow.unidades_mes_ant || 0) + " u. · Promedio año: " + selRow.promedio_mensual_unidades + " u./mes",
      },
      {
        cls: "navy",
        label: "Gasto en Órdenes WM",
        val: fmtMXN0(selRow.gasto_wm),
        sub: "Mes anterior: " + fmtMXN0(selRow.gasto_mes_ant || 0) + " · Promedio: " + fmtMXN0(selRow.promedio_mensual_gasto || 0) + "/mes",
      },
      {
        cls: "amber",
        label: "Costo Promedio por Unidad WM",
        val: fmtMXN0(selRow.costo_prom_unidad),
        sub: "Promedio otros meses: " + fmtMXN0(selRow.costo_prom_hist_unidad) + " / unidad",
      },
    ]);

    document.getElementById("wm-brand-table-title").textContent =
      "Preventivos (WM) por Marca — " + m.label;

    const mobWmBox = document.getElementById("mob-wm-cards");
    if (mobWmBox) {
      mobWmBox.innerHTML = wmRows.map(function (r) {
        if (r.marca !== "TOTAL TALLER" && !matchesBrandFilter(r.marca)) return "";
        const isTot = r.marca === "TOTAL TALLER";
        const pctU = r.promedio_mensual_unidades > 0 ? Math.min(100, (r.unidades_wm / r.promedio_mensual_unidades) * 100) : (r.unidades_wm > 0 ? 100 : 0);
        const ecoStr = (r.economicos || []).length ? r.economicos.join(", ") : "Sin ingresos WM";
        return (
          '<div class="mob-brand-card' + (isTot ? " is-total" : "") + '" onclick="this.classList.toggle(\'open\')">' +
            '<div class="mob-bc-top">' +
              '<div class="mob-bc-name">' + r.marca + ' <span class="pill pill-safe">' + r.unidades_wm + ' u.</span></div>' +
              '<div class="mob-bc-amount">' + fmtMXN0(r.gasto_wm) + '</div>' +
            '</div>' +
            '<div class="mob-bc-sub">' +
              '<span>Mes ant.: ' + (r.unidades_mes_ant || 0) + ' u. (' + fmtMXN0(r.gasto_mes_ant || 0) + ')</span>' +
              '<span>Prom: ' + r.promedio_mensual_unidades + ' u./mes</span>' +
            '</div>' +
            '<div class="mob-prog-track">' +
              '<div class="mob-prog-fill" style="width:' + pctU.toFixed(0) + '%;background:#0d9488;"></div>' +
            '</div>' +
            (isTot ? "" : '<div class="mob-bc-drawer"><strong>Autobuses:</strong> ' + ecoStr + '</div>') +
          '</div>'
        );
      }).join("");
    }

    let bHtml =
      "<thead><tr>" +
      "<th>Marca</th>" +
      "<th class='center'>Unidades Mes</th>" +
      "<th class='center'>Mes Ant.</th>" +
      "<th class='center'>Prom. Mes</th>" +
      "<th class='num'>Gasto WM Mes</th>" +
      "<th class='num'>Gasto Mes Ant.</th>" +
      "<th class='num'>Prom. Gasto Mes</th>" +
      "<th class='num'>Costo / Unidad</th>" +
      "<th>Autobuses con WM</th>" +
      "</tr></thead><tbody>";

    wmRows.forEach(function (r) {
      if (r.marca !== "TOTAL TALLER" && !matchesBrandFilter(r.marca)) return;
      const isTot = r.marca === "TOTAL TALLER";
      const ecoList = (r.economicos || []);
      const ecoTxt = isTot
        ? "<strong>" + r.unidades_wm + " unidades</strong>"
        : (ecoList.length
            ? (ecoList.slice(0, 9).join(", ") + (ecoList.length > 9 ? " (+" + (ecoList.length - 9) + ")" : ""))
            : "<span style='color:#82768f;'>—</span>");
      const uBadgeCls = r.unidades_wm > 0 ? "pill-safe" : "pill-info";

      bHtml +=
        "<tr" + (isTot ? ' class="total-row"' : "") + ">" +
        "<td><strong>" + r.marca + "</strong></td>" +
        "<td class='center'><span class='pill " + uBadgeCls + "'>" + r.unidades_wm + " u.</span></td>" +
        "<td class='center'>" + (r.unidades_mes_ant || 0) + " u.</td>" +
        "<td class='center'>" + r.promedio_mensual_unidades + " u.</td>" +
        "<td class='num'><strong>" + fmtMXN0(r.gasto_wm) + "</strong></td>" +
        "<td class='num'>" + fmtMXN0(r.gasto_mes_ant || 0) + "</td>" +
        "<td class='num'>" + fmtMXN0(r.promedio_mensual_gasto || 0) + "</td>" +
        "<td class='num'>" + fmtMXN0(r.costo_prom_unidad) + "</td>" +
        "<td style='max-width:290px;overflow:hidden;text-overflow:ellipsis;' title='" + ecoList.join(", ") + "'>" + ecoTxt + "</td>" +
        "</tr>";
    });
    bHtml += "</tbody>";
    document.getElementById("tbl-wm-brands").innerHTML = bHtml;

    const uDetail = (p.wm_units_detail || []).filter(function (u) { return matchesBrandFilter(u.marca); });
    let uHtml =
      "<thead><tr><th>Fecha</th><th>Unidad</th><th>Marca</th><th>Tipo</th><th class='num'>Kms</th><th class='num'>Gasto WM</th></tr></thead><tbody>";
    if (!uDetail.length) {
      uHtml += "<tr><td colspan='6' class='center'>Sin órdenes WM en este filtro.</td></tr>";
    } else {
      uDetail.forEach(function (u) {
        uHtml +=
          "<tr><td>" + u.fecha + "</td><td><strong>" + u.autobus + "</strong></td><td>" + u.marca + "</td>" +
          "<td>" + u.tipo + "</td>" +
          "<td class='num'>" + (u.kms ? Number(u.kms).toLocaleString("es-MX") : "-") + "</td>" +
          "<td class='num'><strong>" + fmtMXN0(u.importe_wm) + "</strong></td></tr>";
      });
    }
    uHtml += "</tbody>";
    document.getElementById("tbl-wm-units").innerHTML = uHtml;

    updatePreventiveSimulator();

    if (state.activeTab === "tab-preventivos") {
      renderPreventiveCharts(m);
    }
  }

  function updatePreventiveSimulator() {
    const m = getCurrentMonthData();
    const wmRows = (m.preventive_And_rubros && m.preventive_And_rubros.wm_by_brand) || [];
    const simBrandEl = document.getElementById("sim-brand");
    const chosenBrand = simBrandEl ? simBrandEl.value : "TOTAL TALLER";
    const row =
      wmRows.find(function (r) { return r.marca === chosenBrand; }) ||
      wmRows[wmRows.length - 1] ||
      { costo_prom_hist_unidad: 2800, costo_prom_unidad: 2800 };

    const unitCost = row.costo_prom_hist_unidad > 0 ? row.costo_prom_hist_unidad : (row.costo_prom_unidad || 2800);
    const nBuses = Math.max(0, parseInt(document.getElementById("sim-buses").value || "0", 10));
    const estTotal = nBuses * unitCost;

    const brandPttoRow =
      m.brands_table.find(function (b) { return b.marca === chosenBrand; }) ||
      m.brands_table[m.brands_table.length - 1];
    const curPtto = brandPttoRow.ref_ptto || 1;
    const pctPtto = (estTotal / curPtto) * 100;

    document.getElementById("sim-result").innerHTML =
      "Costo estimado: <span style='color:#5f2167;font-size:17px;font-weight:800;'>" + fmtMXN0(estTotal) + "</span> " +
      "(" + pctPtto.toFixed(1) + "% del presupuesto de " + chosenBrand + ") · " +
      "<span style='font-weight:500;color:#584d63;'>Promedio WM: " + fmtMXN0(unitCost) + " / unidad</span>";
  }

  function renderPreventiveCharts(m) {
    const p = m.preventive_And_rubros;

    // Gráfica 1: Unidades WM por Marca (Mes Actual vs Mes Anterior vs Promedio Mensual)
    const chWmBrands = getChart("chart-wm-brands");
    if (chWmBrands) {
      const bRows = (p.wm_by_brand || []).filter(function (r) {
        return r.marca !== "TOTAL TALLER" && (r.unidades_wm > 0 || (r.unidades_mes_ant || 0) > 0 || r.promedio_mensual_unidades > 0);
      });
      const labels = bRows.map(function (r) { return shortBrandLabel(r.marca); });
      chWmBrands.setOption({
        animation: false,
        tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
        legend: { bottom: 0, data: ["Este Mes", "Mes Anterior", "Promedio Mensual"] },
        grid: { left: 46, right: 18, top: 24, bottom: 48 },
        xAxis: { type: "category", data: labels, axisLabel: { fontSize: 10.5, rotate: 14 } },
        yAxis: { type: "value", minInterval: 1 },
        series: [
          {
            name: "Este Mes",
            type: "bar",
            barMaxWidth: 24,
            label: { show: true, position: "top", fontSize: 10, fontWeight: "bold", color: "#5f2167" },
            itemStyle: { color: "#5f2167", borderRadius: [4, 4, 0, 0] },
            data: bRows.map(function (r) { return r.unidades_wm; }),
          },
          {
            name: "Mes Anterior",
            type: "bar",
            barMaxWidth: 24,
            itemStyle: { color: "#0d9488", borderRadius: [4, 4, 0, 0] },
            data: bRows.map(function (r) { return r.unidades_mes_ant || 0; }),
          },
          {
            name: "Promedio Mensual",
            type: "line",
            symbolSize: 7,
            lineStyle: { width: 2.2, type: "dashed", color: "#da291c" },
            itemStyle: { color: "#da291c" },
            data: bRows.map(function (r) { return r.promedio_mensual_unidades; }),
          },
        ],
      }, true);
    }

    // Gráfica 2: Comparativo Mes a Mes (Enero - Diciembre) de Gasto WM y Unidades WM
    const chMonthly = getChart("chart-prev-monthly");
    if (chMonthly) {
      const ac = SUMMARY.annual_comparison || [];
      const bKey = state.brandFilter === "ALL" ? "TOTAL TALLER" : state.brandFilter;
      const titleEl = document.getElementById("wm-monthly-chart-title");
      if (titleEl) {
        titleEl.textContent = "Gasto y Unidades WM por Mes (" + bKey + ")";
      }
      const monthlyGasto = ac.map(function (x) {
        if (x.wm_by_brand && x.wm_by_brand[bKey]) return x.wm_by_brand[bKey].gasto;
        return bKey === "TOTAL TALLER" ? x.wm_directo : 0;
      });
      const monthlyUnits = ac.map(function (x) {
        if (x.wm_by_brand && x.wm_by_brand[bKey]) return x.wm_by_brand[bKey].unidades;
        return bKey === "TOTAL TALLER" ? x.unidades_wm : 0;
      });

      chMonthly.setOption({
        animation: false,
        tooltip: { trigger: "axis" },
        legend: { bottom: 0, data: ["Gasto WM ($)", "Unidades WM"] },
        grid: { left: 62, right: 44, top: 24, bottom: 46 },
        xAxis: { type: "category", data: ac.map(function (x) { return x.label; }) },
        yAxis: [
          { type: "value", axisLabel: { formatter: function (v) { return fmtShortK(v); } } },
          { type: "value", minInterval: 1, splitLine: { show: false } },
        ],
        series: [
          {
            name: "Gasto WM ($)",
            type: "bar",
            barMaxWidth: 30,
            itemStyle: { color: "#0d9488", borderRadius: [5, 5, 0, 0] },
            data: monthlyGasto,
          },
          {
            name: "Unidades WM",
            type: "line",
            yAxisIndex: 1,
            symbolSize: 8,
            label: { show: true, position: "top", fontSize: 10, fontWeight: "bold", color: "#da291c" },
            lineStyle: { width: 2.6, color: "#da291c" },
            itemStyle: { color: "#da291c" },
            data: monthlyUnits,
          },
        ],
      }, true);
    }
  }

  // ===================== 3. UNIDADES Y GRUPOS (SOLO REFACCIONES WI,WL,WN,WG,WR,W2,WE) =====================
  function getActiveGmecList(m) {
    if (state.brandFilter !== "ALL" && m.grupos_mecanicos_por_marca && m.grupos_mecanicos_por_marca[state.brandFilter]) {
      return m.grupos_mecanicos_por_marca[state.brandFilter];
    }
    return m.grupos_mecanicos || [];
  }

  function getActiveGautList(m) {
    if (state.brandFilter !== "ALL" && m.grupos_autonomos_por_marca && m.grupos_autonomos_por_marca[state.brandFilter]) {
      return m.grupos_autonomos_por_marca[state.brandFilter];
    }
    return m.grupos_autonomos_areas || [];
  }

  function renderTabGruposPareto(m) {
    const gmList = getActiveGmecList(m);
    const totalGrupos = gmList.reduce(function (s, g) { return s + g.importe; }, 0);
    const topGm = gmList.slice().sort(function (a, b) { return b.importe - a.importe; })[0] || { nombre: "-", importe: 0 };

    const brandForUnits = state.brandFilter === "ALL" ? state.topUnitsBrand : state.brandFilter;
    const topUnit = ((m.top_unidades_por_marca || {})[brandForUnits] || [])[0];

    renderKpiCards("kpi-grupos", [
      {
        cls: "navy",
        label: "Gasto Refacciones en Grupos" + (state.brandFilter === "ALL" ? "" : " (" + state.brandFilter + ")"),
        val: fmtMXN0(totalGrupos),
        sub: "Órdenes WI, WL, WN, WG, WR, W2 y WE",
      },
      {
        cls: "crimson",
        label: "Grupo Mecánico Principal",
        val: topGm.nombre,
        sub: fmtMXN0(topGm.importe) + " en el mes",
      },
      {
        cls: "amber",
        label: "Unidad de Mayor Gasto (" + brandForUnits + ")",
        val: topUnit ? ("Unidad " + topUnit.autobus) : "Sin cargos",
        sub: topUnit ? (fmtMXN0(topUnit.ref_importe) + " · " + topUnit.gpo_mec_principal) : "—",
      },
    ]);

    renderTopUnitsByBrandTable(m);
    if (state.activeTab === "tab-grupos-pareto") {
      renderGruposCharts(m);
      renderTopUnitsByBrandSection(m);
      renderParetoSection(m);
    }
  }

  function renderTopUnitsByBrandTable(m) {
    const brandMap = m.top_unidades_por_marca || {};
    const list = brandMap[state.topUnitsBrand] || [];
    const tbl = document.getElementById("tbl-brand-units");
    if (!tbl) return;

    let html =
      "<thead><tr>" +
      "<th>Unidad</th><th>Tipo / Modelo</th><th class='center'>Folios</th>" +
      "<th>Grupo Principal</th><th>Refacción de Mayor Costo</th><th class='num'>Gasto Refacciones</th>" +
      "</tr></thead><tbody>";

    if (!list.length) {
      html += "<tr><td colspan='6' class='center'>Sin cargos de refacciones para " + state.topUnitsBrand + " en este mes.</td></tr>";
    } else {
      list.forEach(function (u, idx) {
        const subNote = (state.topUnitsBrand === "TEPER" && u.submarca && u.submarca !== "TEPER")
          ? " <span class='pill pill-info'>" + u.submarca.replace("TEPER ", "") + "</span>"
          : "";
        html +=
          "<tr>" +
          "<td><strong>#" + (idx + 1) + " · Unidad " + u.autobus + "</strong>" + subNote + "</td>" +
          "<td>" + u.tipo + (u.modelo ? " (" + u.modelo + ")" : "") + "</td>" +
          "<td class='center'>" + u.ordenes + "</td>" +
          "<td><span class='pill pill-info'>" + u.gpo_mec_principal + "</span></td>" +
          "<td>" + u.refaccion_top + " (<strong>" + fmtMXN0(u.refaccion_top_importe) + "</strong>)</td>" +
          "<td class='num'><strong>" + fmtMXN(u.ref_importe) + "</strong></td>" +
          "</tr>";
      });
    }
    html += "</tbody>";
    tbl.innerHTML = html;
  }

  function renderTopUnitsByBrandSection(m) {
    renderTopUnitsByBrandTable(m);
    const chart = getChart("chart-brand-units");
    if (!chart) return;
    const brandMap = m.top_unidades_por_marca || {};
    const list = (brandMap[state.topUnitsBrand] || []).slice(0, 10).reverse();

    if (!list.length) {
      chart.clear();
      return;
    }
    const isMob = window.innerWidth <= 640;
    chart.setOption({
      animation: false,
      tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
      grid: { left: isMob ? 88 : 108, right: 64, top: 14, bottom: 26 },
      xAxis: {
        type: "value",
        splitNumber: isMob ? 3 : 5,
        axisLabel: { formatter: function (v) { return fmtShortK(v); } },
      },
      yAxis: {
        type: "category",
        data: list.map(function (u) { return "Unidad " + u.autobus; }),
        axisLabel: { fontSize: 11, fontWeight: "bold" },
      },
      series: [
        {
          name: "Gasto Refacciones",
          type: "bar",
          barMaxWidth: 24,
          label: {
            show: true,
            position: "right",
            fontSize: 10.5,
            fontWeight: "bold",
            color: "#3b0d45",
            formatter: function (p) { return fmtShortK(p.value); },
          },
          itemStyle: { color: "#5f2167", borderRadius: [0, 6, 6, 0] },
          data: list.map(function (u) { return u.ref_importe; }),
        },
      ],
    }, true);
  }

  function renderGruposCharts(m) {
    const chMec = getChart("chart-gmec");
    if (chMec) {
      const gm = getActiveGmecList(m).slice().sort(function (a, b) { return a.importe - b.importe; });
      const isMob = window.innerWidth <= 640;
      chMec.setOption({
        animation: false,
        tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
        grid: { left: isMob ? 124 : 152, right: 62, top: 14, bottom: 24 },
        xAxis: { type: "value", splitNumber: isMob ? 3 : 5, axisLabel: { formatter: function (v) { return fmtShortK(v); } } },
        yAxis: { type: "category", data: gm.map(function (g) { return g.nombre; }), axisLabel: { fontSize: isMob ? 10 : 11 } },
        series: [{
          name: "Refacciones",
          type: "bar",
          barMaxWidth: 20,
          label: {
            show: true,
            position: "right",
            fontSize: 10,
            color: "#3b0d45",
            formatter: function (p) { return p.value > 0 ? fmtShortK(p.value) : ""; },
          },
          itemStyle: { color: "#5f2167", borderRadius: [0, 5, 5, 0] },
          data: gm.map(function (g) { return g.importe; }),
        }],
      }, true);
    }

    const chAut = getChart("chart-gaut");
    if (chAut) {
      const ga = getActiveGautList(m);
      const isMob = window.innerWidth <= 640;
      const adoPalette = ["#5f2167", "#da291c", "#0d9488", "#d97706", "#7c3aed", "#2563eb"];
      chAut.setOption({
        animation: false,
        tooltip: { trigger: "item", formatter: "{b}: <strong>${c}</strong> ({d}%)" },
        legend: { bottom: 0, type: "scroll" },
        series: [{
          type: "pie",
          radius: isMob ? ["34%", "58%"] : ["38%", "68%"],
          center: ["50%", "44%"],
          label: { show: !isMob, formatter: "{b}\n{d}%", fontSize: 11 },
          data: ga.map(function (x, i) {
            return {
              name: x.area,
              value: x.importe,
              itemStyle: { color: adoPalette[i % adoPalette.length] },
            };
          }),
        }],
      }, true);
    }
  }

  function getParetoDataset(m) {
    if (state.paretoMode === "BUSES") {
      return (m.pareto_unidades || []).filter(function (u) {
        return state.brandFilter === "ALL" || String(u.label).toUpperCase().indexOf("(" + state.brandFilter) !== -1;
      });
    }
    if (state.paretoMode === "TYPES") {
      const types = (m.tipos_autobus || []).filter(function (t) { return matchesBrandFilter(t.marca); });
      const tot = types.reduce(function (s, t) { return s + t.importe; }, 0) || 1;
      let acc = 0;
      return types.slice(0, 20).map(function (t, idx) {
        acc += t.importe;
        return {
          rank: idx + 1,
          key: t.marca + " · " + t.tipo,
          label: t.marca + " · " + t.tipo + " (" + t.unidades_activas + " u.)",
          qty: t.unidades_activas,
          amount: t.importe,
          share_pct: Number(((t.importe / tot) * 100).toFixed(1)),
          cum_pct: Number(((acc / tot) * 100).toFixed(1)),
        };
      });
    }
    if (state.brandFilter !== "ALL" && m.pareto_refacciones_por_marca && m.pareto_refacciones_por_marca[state.brandFilter]) {
      return m.pareto_refacciones_por_marca[state.brandFilter];
    }
    return m.pareto_refacciones || [];
  }

  function renderParetoSection(m) {
    const data = getParetoDataset(m).slice(0, 15);
    const chart = getChart("chart-pareto");
    if (chart) {
      const rev = data.slice().reverse();
      const isMob = window.innerWidth <= 640;
      const shortLabels = rev.map(function (d) {
        const s = (d.label || d.key).replace(/^MX\d+\s*·\s*/, "");
        const maxLen = isMob ? 18 : 30;
        return s.length > maxLen ? s.slice(0, maxLen) + "…" : s;
      });
      chart.setOption({
        animation: false,
        tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
        grid: { left: isMob ? 132 : 225, right: 64, top: 14, bottom: 26 },
        xAxis: { type: "value", axisLabel: { formatter: function (v) { return fmtShortK(v); } } },
        yAxis: { type: "category", data: shortLabels, axisLabel: { fontSize: 10.5 } },
        series: [
          {
            name: "Importe",
            type: "bar",
            barMaxWidth: 20,
            label: {
              show: true,
              position: "right",
              fontSize: 10,
              fontWeight: "bold",
              color: "#3b0d45",
              formatter: function (p) { return fmtShortK(p.value); },
            },
            itemStyle: { color: "#5f2167", borderRadius: [0, 5, 5, 0] },
            data: rev.map(function (d) { return d.amount; }),
          },
        ],
      }, true);
    }

    let html =
      "<thead><tr><th>#</th><th>Descripción</th><th class='num'>Piezas / Unid.</th>" +
      "<th class='num'>Importe</th><th class='num'>% del Gasto</th></tr></thead><tbody>";
    data.forEach(function (d, idx) {
      html +=
        "<tr><td>" + (idx + 1) + "</td><td><strong>" + d.label + "</strong></td>" +
        "<td class='num'>" + d.qty + "</td><td class='num'><strong>" + fmtMXN(d.amount) + "</strong></td>" +
        "<td class='num'>" + Number(d.share_pct || 0).toFixed(1) + "%</td></tr>";
    });
    html += "</tbody>";
    document.getElementById("tbl-pareto").innerHTML = html;
  }

  // ===================== 4. TALLER EXTERNO (SEPARADO) =====================
  function renderTabTallerExterno(m) {
    const te = m.taller_externo || { ptto_total: 0, real_total: 0, var_total: 0, unidades_atendidas: 0, trabajos_total: 0, by_brand: [], top_unidades_all: [], top_unidades_por_marca: {}, top_conceptos: [] };
    const bRows = te.by_brand || [];
    const targetBrand = state.brandFilter === "ALL" ? "TOTAL TALLER" : state.brandFilter;
    const selRow =
      bRows.find(function (r) { return r.marca === targetBrand; }) ||
      bRows[bRows.length - 1] ||
      { marca: "TOTAL TALLER", ptto: 0, real: 0, var: 0, unidades: 0, trabajos: 0 };

    renderKpiCards("kpi-taller-ext", [
      {
        cls: selRow.real > selRow.ptto && selRow.ptto > 0 ? "crimson" : "emerald",
        label: "Gasto Taller Externo (" + selRow.marca + ")",
        val: fmtMXN0(selRow.real),
        sub: "Presupuesto mes: " + fmtMXN0(selRow.ptto),
      },
      {
        cls: selRow.var > 0 ? "amber" : "emerald",
        label: "Diferencia vs Presupuesto",
        val: fmtMXN0(selRow.var),
        sub: selRow.var > 0 ? "Por arriba del presupuesto" : "Dentro del presupuesto",
      },
      {
        cls: "navy",
        label: "Unidades Atendidas en Externo",
        val: (selRow.unidades || 0) + " unidades",
        sub: (selRow.trabajos || 0) + " trabajos facturados en el mes",
      },
    ]);

    // Tabla por marca
    let bHtml =
      "<thead><tr><th>Marca</th><th class='num'>Presupuesto</th><th class='num'>Real</th><th class='num'>Variación</th><th class='center'>Unidades</th><th class='center'>Trabajos</th></tr></thead><tbody>";
    bRows.forEach(function (r) {
      if (r.marca !== "TOTAL TALLER" && !matchesBrandFilter(r.marca)) return;
      const isTot = r.marca === "TOTAL TALLER";
      bHtml +=
        "<tr" + (isTot ? ' class="total-row"' : "") + ">" +
        "<td><strong>" + r.marca + "</strong></td>" +
        "<td class='num'>" + fmtMXN0(r.ptto) + "</td>" +
        "<td class='num'><strong>" + fmtMXN0(r.real) + "</strong></td>" +
        varCell(r.var) +
        "<td class='center'>" + r.unidades + "</td>" +
        "<td class='center'>" + r.trabajos + "</td></tr>";
    });
    bHtml += "</tbody>";
    document.getElementById("tbl-te-brands").innerHTML = bHtml;

    // Tabla Unidades Taller Externo
    const uList = state.brandFilter === "ALL"
      ? (te.top_unidades_all || [])
      : ((te.top_unidades_por_marca || {})[state.brandFilter] || []);
    let uHtml =
      "<thead><tr><th>Unidad</th><th>Marca</th><th class='center'>Trabajos</th><th>Trabajo Principal</th><th class='num'>Gasto Externo</th></tr></thead><tbody>";
    if (!uList.length) {
      uHtml += "<tr><td colspan='5' class='center'>Sin cargos de Taller Externo en este filtro.</td></tr>";
    } else {
      uList.forEach(function (u) {
        uHtml +=
          "<tr><td><strong>Unidad " + u.autobus + "</strong></td><td>" + u.marca + "</td>" +
          "<td class='center'>" + u.trabajos + "</td>" +
          "<td>" + u.trabajo_principal + "</td>" +
          "<td class='num'><strong>" + fmtMXN(u.importe) + "</strong></td></tr>";
      });
    }
    uHtml += "</tbody>";
    document.getElementById("tbl-te-units").innerHTML = uHtml;

    if (state.activeTab === "tab-taller-ext") {
      renderTallerExternoCharts(m);
    }
  }

  function renderTallerExternoCharts(m) {
    const te = m.taller_externo || {};
    const chBrands = getChart("chart-te-brands");
    if (chBrands) {
      const rows = (te.by_brand || []).filter(function (r) { return r.marca !== "TOTAL TALLER" && (r.ptto > 0 || r.real > 0); });
      chBrands.setOption({
        animation: false,
        tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
        legend: { bottom: 0, data: ["Presupuesto", "Real Taller Externo"] },
        grid: { left: 62, right: 18, top: 22, bottom: 48 },
        xAxis: { type: "category", data: rows.map(function (r) { return shortBrandLabel(r.marca); }), axisLabel: { fontSize: 10.5, rotate: 14 } },
        yAxis: { type: "value", axisLabel: { formatter: function (v) { return fmtShortK(v); } } },
        series: [
          {
            name: "Presupuesto",
            type: "bar",
            barMaxWidth: 26,
            itemStyle: { color: "#cbc2d6", borderRadius: [4, 4, 0, 0] },
            data: rows.map(function (r) { return r.ptto; }),
          },
          {
            name: "Real Taller Externo",
            type: "bar",
            barMaxWidth: 26,
            itemStyle: { color: "#da291c", borderRadius: [4, 4, 0, 0] },
            data: rows.map(function (r) { return r.real; }),
          },
        ],
      }, true);
    }

    const chJobs = getChart("chart-te-jobs");
    if (chJobs) {
      const jobs = (te.top_conceptos || []).slice(0, 10).reverse();
      const isMob = window.innerWidth <= 640;
      if (!jobs.length) {
        chJobs.clear();
        return;
      }
      chJobs.setOption({
        animation: false,
        tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
        grid: { left: isMob ? 130 : 210, right: 62, top: 14, bottom: 24 },
        xAxis: { type: "value", axisLabel: { formatter: function (v) { return fmtShortK(v); } } },
        yAxis: {
          type: "category",
          data: jobs.map(function (j) {
            const s = String(j.label || "").replace(/^\S+\s*·\s*/, "");
            const lim = isMob ? 18 : 28;
            return s.length > lim ? s.slice(0, lim) + "…" : s;
          }),
          axisLabel: { fontSize: 10.5 },
        },
        series: [{
          name: "Taller Externo",
          type: "bar",
          barMaxWidth: 20,
          label: {
            show: true,
            position: "right",
            fontSize: 10,
            fontWeight: "bold",
            color: "#b51d12",
            formatter: function (p) { return fmtShortK(p.value); },
          },
          itemStyle: { color: "#da291c", borderRadius: [0, 5, 5, 0] },
          data: jobs.map(function (j) { return j.amount; }),
        }],
      }, true);
    }
  }

  // ===================== 5. GARANTÍAS (< 1 AÑO) =====================
  function getFilteredWarranties(m) {
    return (m.warranties.warranty_alerts || []).filter(function (a) {
      if (!matchesBrandFilter(a.marca)) return false;
      if (state.warrantyMode === "NO_TIRES" && a.es_llanta) return false;
      if (state.warrantyMode === "DIRECT_CONFIRMED" && (a.es_llanta || a.requiere_validar_posicion)) return false;
      if (state.warrantyMode === "VALIDATE_POS" && (a.es_llanta || !a.requiere_validar_posicion)) return false;
      if (state.warrantyMode === "CRITICAL_ONLY" && !a.es_critico) return false;
      if (state.warrantySearch) {
        const hay = (a.autobus + " " + a.articulo + " " + a.descripcion + " " + a.categoria + " " + (a.posicion_mensaje || "")).toUpperCase();
        if (hay.indexOf(state.warrantySearch) === -1) return false;
      }
      return true;
    });
  }

  function renderTabGarantias(m) {
    const w = m.warranties;
    document.getElementById("badge-warranties").textContent = String(w.total_alerts_month);
    const mobDot = document.getElementById("mob-badge-war");
    if (mobDot) {
      if (w.total_alerts_month > 0) mobDot.classList.add("visible");
      else mobDot.classList.remove("visible");
    }

    const list = getFilteredWarranties(m);
    const directList = list.filter(function (a) { return !a.requiere_validar_posicion; });
    const posCheckList = list.filter(function (a) { return a.requiere_validar_posicion; });
    const directAmt = directList.reduce(function (s, a) { return s + a.importe_actual; }, 0);
    const posCheckAmt = posCheckList.reduce(function (s, a) { return s + a.importe_actual; }, 0);
    const todayCnt = list.filter(function (a) { return a.es_ultimo_corte; }).length;

    renderKpiCards("kpi-garantias", [
      {
        cls: "crimson",
        label: "Garantías Directas (< 1 Año)",
        val: directList.length + " piezas (" + fmtMXN0(directAmt) + ")",
        sub: "Mismo autobús y componente en menos de 365 días",
      },
      {
        cls: "amber",
        label: "Por Validar Posición",
        val: posCheckList.length + " cargos (" + fmtMXN0(posCheckAmt) + ")",
        sub: "Baterías, cámaras o frenos (revisar posición en orden)",
      },
      {
        cls: todayCnt > 0 ? "crimson" : "emerald",
        label: "En el Último Corte (" + w.cutoff_date + ")",
        val: todayCnt + " detectadas",
        sub: "Para trámite inmediato en almacén",
      },
    ]);

    renderWarrantiesTable(m);
    renderExpensiveCatalogTable(m);
    if (state.activeTab === "tab-garantias") {
      renderWarrantiesChart(m);
    }
  }

  function renderWarrantiesTable(m) {
    const list = getFilteredWarranties(m);
    let html =
      "<thead><tr>" +
      "<th>Unidad</th><th>Estatus</th><th>Marca</th><th>Refacción</th>" +
      "<th>Cargo Actual</th><th>Cargo Anterior</th>" +
      "<th class='center'>Duración</th><th class='num'>Kms</th><th class='num'>Importe</th>" +
      "</tr></thead><tbody>";

    if (!list.length) {
      html += "<tr><td colspan='9' class='center'>Sin alertas de garantía en este filtro.</td></tr>";
    } else {
      list.forEach(function (a) {
        let posBadge = a.requiere_validar_posicion
          ? '<span class="pill pill-watch">' + (a.posicion_mensaje || "Validar Posición") + "</span>"
          : '<span class="pill pill-risk">' + (a.posicion_mensaje || "Garantía Directa") + "</span>";
        if (a.es_ultimo_corte) {
          posBadge += ' <span class="pill pill-info">NUEVA</span>';
        }

        const kmsTxt = a.kms_recorridos !== null ? Number(a.kms_recorridos).toLocaleString("es-MX") + " km" : "—";
        html +=
          "<tr>" +
          "<td><strong>Unidad " + a.autobus + "</strong></td>" +
          "<td>" + posBadge + "</td>" +
          "<td>" + a.marca + "</td>" +
          "<td><strong>" + a.articulo + "</strong> · " + a.descripcion + "</td>" +
          "<td>" + a.fecha_actual + " (" + a.folio_actual + ")</td>" +
          "<td>" + a.fecha_anterior + " (" + a.folio_anterior + ")</td>" +
          "<td class='center'><strong style='color:#da291c;'>" + a.dias_rendimiento + " d</strong></td>" +
          "<td class='num'>" + kmsTxt + "</td>" +
          "<td class='num'><strong>" + fmtMXN(a.importe_actual) + "</strong></td>" +
          "</tr>";
      });
    }
    html += "</tbody>";
    document.getElementById("tbl-warranties").innerHTML = html;
  }

  function renderExpensiveCatalogTable(m) {
    const cat = (m.warranties.expensive_catalog || []).filter(function (c) {
      if (state.warrantyMode === "NO_TIRES" && c.es_llanta) return false;
      if (state.warrantyMode === "CRITICAL_ONLY" && !c.es_critico) return false;
      if (!matchesBrandFilter(c.ultimo_cargo_marca) && state.brandFilter !== "ALL") return false;
      if (state.catalogSearch) {
        const hay = (c.articulo + " " + c.descripcion + " " + c.ultimo_cargo_autobus + " " + c.categoria).toUpperCase();
        if (hay.indexOf(state.catalogSearch) === -1) return false;
      }
      return true;
    });

    let html =
      "<thead><tr>" +
      "<th>Artículo</th><th>Descripción</th><th class='num'>Precio Unit.</th>" +
      "<th>Último Cargo</th><th>Unidad (Folio)</th>" +
      "<th class='num'>Pzas Mes</th><th class='num'>Gasto Mes</th><th class='center'>Alertas &lt;1a</th>" +
      "</tr></thead><tbody>";

    cat.slice(0, 100).forEach(function (c) {
      const alPill = c.alertas_garantia_mes > 0
        ? '<span class="pill pill-risk">' + c.alertas_garantia_mes + "</span>"
        : '<span class="pill pill-safe">0</span>';
      html +=
        "<tr>" +
        "<td><strong>" + c.articulo + "</strong></td>" +
        "<td>" + c.descripcion + "</td>" +
        "<td class='num'>" + fmtMXN(c.precio_unitario) + "</td>" +
        "<td><strong>" + c.ultimo_cargo_fecha + "</strong></td>" +
        "<td>Unidad <strong>" + c.ultimo_cargo_autobus + "</strong> (" + c.ultimo_cargo_marca + " · " + c.ultimo_cargo_folio + ")</td>" +
        "<td class='num'>" + c.piezas_mes + "</td>" +
        "<td class='num'><strong>" + fmtMXN(c.importe_mes) + "</strong></td>" +
        "<td class='center'>" + alPill + "</td>" +
        "</tr>";
    });
    html += "</tbody>";
    document.getElementById("tbl-expensive-catalog").innerHTML = html;
  }

  function renderWarrantiesChart(m) {
    const chart = getChart("chart-warranties");
    if (!chart) return;
    const list = getFilteredWarranties(m);
    const byCat = {};
    list.forEach(function (a) {
      if (!byCat[a.categoria]) byCat[a.categoria] = { amt: 0, cnt: 0 };
      byCat[a.categoria].amt += a.importe_actual;
      byCat[a.categoria].cnt += 1;
    });
    const cats = Object.keys(byCat).sort(function (a, b) { return byCat[b].amt - byCat[a].amt; });

    chart.setOption({
      animation: false,
      tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
      grid: { left: 66, right: 24, top: 24, bottom: 52 },
      xAxis: { type: "category", data: cats, axisLabel: { fontSize: 10.5, rotate: 12 } },
      yAxis: { type: "value", axisLabel: { formatter: function (v) { return fmtShortK(v); } } },
      series: [
        {
          name: "Importe en Alerta",
          type: "bar",
          barMaxWidth: 44,
          label: {
            show: true,
            position: "top",
            fontSize: 10.5,
            fontWeight: "bold",
            color: "#b51d12",
            formatter: function (p) { return fmtShortK(p.value); },
          },
          itemStyle: { color: "#da291c", borderRadius: [5, 5, 0, 0] },
          data: cats.map(function (c) { return Number(byCat[c].amt.toFixed(2)); }),
        },
      ],
    }, true);
  }

  // ===================== 6. ACCIDENTES =====================
  function renderTabAccidentes(m) {
    const ac = m.accidents_audit;
    const p = m.preventive_And_rubros;
    document.getElementById("badge-accidents").textContent = String(ac.posibles_golpes_conteo);

    renderKpiCards("kpi-accidentes", [
      {
        cls: "amber",
        label: "Posibles Golpes en Presupuesto",
        val: fmtMXN0(ac.posibles_golpes_en_presupuesto_monto),
        sub: ac.posibles_golpes_conteo + " piezas por revisar si pasan a WJ / WA",
      },
      {
        cls: "emerald",
        label: "Bonificaciones Recuperadas",
        val: fmtMXN0(ac.total_bonificaciones_presupuesto),
        sub: ac.conteo_reclasificados + " traspasadas a accidente (" + fmtMXN0(ac.total_reclasificado_accidente) + ")",
      },
      {
        cls: "navy",
        label: "Órdenes de Accidente (WJ + WA)",
        val: fmtMXN0(p.accidente_wj_nuestro_taller + p.accidente_wa_otro_taller),
        sub: "WJ: " + fmtMXN0(p.accidente_wj_nuestro_taller) + " · WA: " + fmtMXN0(p.accidente_wa_otro_taller),
      },
    ]);

    const colRows = (ac.posibles_golpes_alertas || []).filter(function (x) { return matchesBrandFilter(x.marca); });
    let cHtml = "<thead><tr><th>Fecha</th><th>Unidad</th><th>Marca</th><th>Orden</th><th>Folio</th><th>Refacción</th><th class='num'>Cant.</th><th class='num'>Importe</th></tr></thead><tbody>";
    if (!colRows.length) {
      cHtml += "<tr><td colspan='8' class='center'>Sin piezas pendientes por revisar.</td></tr>";
    } else {
      colRows.forEach(function (r) {
        cHtml +=
          "<tr><td>" + r.fecha + "</td><td><strong>" + r.autobus + "</strong></td><td>" + r.marca + "</td>" +
          "<td><span class='pill pill-watch'>" + r.tior + "</span></td><td>" + r.folio + "</td>" +
          "<td><strong>" + r.articulo + "</strong> · " + r.descripcion + "</td>" +
          "<td class='num'>" + r.cantidad_neta + "</td><td class='num'><strong>" + fmtMXN(r.importe_neto) + "</strong></td></tr>";
      });
    }
    cHtml += "</tbody>";
    document.getElementById("tbl-collisions").innerHTML = cHtml;

    const bonRows = (ac.bonificaciones_mes || []).filter(function (x) { return matchesBrandFilter(x.marca); });
    let bHtml = "<thead><tr><th>Fecha</th><th>Unidad</th><th>Marca</th><th>Orden</th><th>Folio</th><th>Refacción</th><th class='num'>Bonificado</th><th class='center'>Traspaso WJ/WA</th></tr></thead><tbody>";
    if (!bonRows.length) {
      bHtml += "<tr><td colspan='8' class='center'>Sin bonificaciones en este mes.</td></tr>";
    } else {
      bonRows.forEach(function (r) {
        const trPill = r.reclasificado_a_accidente
          ? '<span class="pill pill-safe">Pasó a ' + r.tior_accidente + " (" + r.folio_accidente + ")</span>"
          : '<span class="pill pill-info">Bonificación</span>';
        bHtml +=
          "<tr><td>" + r.fecha_bonif + "</td><td><strong>" + r.autobus + "</strong></td><td>" + r.marca + "</td>" +
          "<td>" + r.tior_bonificada + "</td><td>" + r.folio_bonif + "</td>" +
          "<td>" + r.articulo + " · " + r.descripcion + "</td>" +
          "<td class='num neg-var'>-" + fmtMXN(r.importe_recuperado) + "</td>" +
          "<td class='center'>" + trPill + "</td></tr>";
      });
    }
    bHtml += "</tbody>";
    document.getElementById("tbl-bonificaciones").innerHTML = bHtml;
  }

  // ===================== 7. REPORTES EXCEL =====================
  function ensureRawChunkLoaded(mKey, callback) {
    window.TALLER_RAW_CHUNKS = window.TALLER_RAW_CHUNKS || {};
    if (window.TALLER_RAW_CHUNKS[mKey]) {
      callback();
      return;
    }
    const safeKey = mKey.replace("-", "_");
    const script = document.createElement("script");
    script.src = "data/raw_" + safeKey + ".js";
    script.onload = callback;
    script.onerror = function () {
      document.getElementById("raw-summary-banner").textContent =
        "No se pudo cargar el detalle de " + mKey + ".";
    };
    document.body.appendChild(script);
  }

  function renderRawExplorer() {
    const chunk = (window.TALLER_RAW_CHUNKS || {})[state.monthKey];
    if (!chunk) return;

    const isRR = state.rawSource === "RR";
    const srcRows = isRR ? (chunk.rr || []) : (chunk.te || []);

    const filtered = srcRows.filter(function (r) {
      const marcaVal = isRR ? r[2] : r[3];
      if (!matchesBrandFilter(marcaVal)) return false;

      const tiorVal = String(isRR ? r[16] : r[8]).toUpperCase();
      if (state.rawTior === "BUDGET_ONLY") {
        if (isRR && !BUDGET_TIORS.has(tiorVal)) return false;
      } else if (state.rawTior !== "ALL" && tiorVal !== state.rawTior) {
        return false;
      }

      if (isRR && state.rawGmec !== "ALL" && String(r[17]) !== state.rawGmec) {
        return false;
      }

      if (state.rawBus && String(r[0]).toUpperCase().indexOf(state.rawBus) === -1) {
        return false;
      }

      const impVal = Number(isRR ? r[14] : r[13]);
      if (state.rawSign === "POS" && impVal < 0) return false;
      if (state.rawSign === "NEG" && impVal >= 0) return false;

      if (state.rawSearch) {
        const hay = isRR
          ? (r[7] + " " + r[8] + " " + r[10] + " " + r[15] + " " + r[3]).toUpperCase()
          : (r[7] + " " + r[9] + " " + r[10] + " " + r[11] + " " + r[5]).toUpperCase();
        if (hay.indexOf(state.rawSearch) === -1) return false;
      }
      return true;
    });

    state.rawFilteredCache = filtered;
    const sumImporte = filtered.reduce(function (s, r) { return s + Number(isRR ? r[14] : r[13]); }, 0);
    document.getElementById("raw-summary-banner").innerHTML =
      "<strong>" + filtered.length.toLocaleString("es-MX") + "</strong> movimientos · " +
      "Total: <span style='color:#5f2167;font-weight:800;'>" + fmtMXN(sumImporte) + "</span>";

    renderRawTablePage();
  }

  function renderRawTablePage() {
    const isRR = state.rawSource === "RR";
    const headers = isRR ? RR_HEADERS : TE_HEADERS;
    const rows = state.rawFilteredCache;
    const totalPages = Math.max(1, Math.ceil(rows.length / state.rawPageSize));
    if (state.rawPage > totalPages) state.rawPage = totalPages;

    const start = (state.rawPage - 1) * state.rawPageSize;
    const slice = rows.slice(start, start + state.rawPageSize);

    let html = "<thead><tr>" + headers.map(function (h) { return "<th>" + h + "</th>"; }).join("") + "</tr></thead><tbody>";
    if (!slice.length) {
      html += "<tr><td colspan='" + headers.length + "' class='center'>Sin registros con los filtros aplicados.</td></tr>";
    } else {
      slice.forEach(function (r) {
        html += "<tr>" + r.map(function (cell, idx) {
          if (isRR && (idx === 13 || idx === 14)) {
            const cls = Number(cell) < 0 ? "num neg-var" : "num";
            return '<td class="' + cls + '">' + fmtMXN(cell) + "</td>";
          }
          if (!isRR && idx === 13) {
            return '<td class="num">' + fmtMXN(cell) + "</td>";
          }
          return "<td>" + (cell !== null && cell !== undefined ? cell : "") + "</td>";
        }).join("") + "</tr>";
      });
    }
    html += "</tbody>";
    document.getElementById("tbl-raw-explorer").innerHTML = html;
    document.getElementById("raw-page-info").textContent =
      "Página " + state.rawPage + " de " + totalPages;
  }

  // ===================== EXPORTACIONES A EXCEL (.XLSX) =====================
  function bindExcelExports() {
    document.getElementById("btn-xlsx-cp").addEventListener("click", function () {
      const m = getCurrentMonthData();
      window.TallerExport.exportSheetsToExcel([buildCostoPrimoSheet(m)], "Costo_Primo_" + m.label);
    });

    document.getElementById("btn-xlsx-forecast").addEventListener("click", function () {
      const m = getCurrentMonthData();
      window.TallerExport.exportSheetsToExcel([buildForecastSheet(m)], "Proyeccion_Mes_" + m.label);
    });

    const btnWmBrands = document.getElementById("btn-xlsx-wm-brands");
    if (btnWmBrands) {
      btnWmBrands.addEventListener("click", function () {
        const m = getCurrentMonthData();
        const rows = (m.preventive_And_rubros.wm_by_brand || []).map(function (r) {
          return [
            r.marca, r.unidades_wm, r.unidades_mes_ant || 0, r.promedio_mensual_unidades,
            r.gasto_wm, r.gasto_mes_ant || 0, r.promedio_mensual_gasto || 0, r.costo_prom_unidad,
            (r.economicos || []).join(", ")
          ];
        });
        window.TallerExport.exportSheetsToExcel(
          [{ name: "WM por Marca", headers: ["Marca", "Unidades Mes", "Unidades Mes Ant.", "Promedio Unidades", "Gasto WM Mes", "Gasto WM Mes Ant.", "Promedio Gasto WM", "Costo / Unidad", "Autobuses"], rows: rows }],
          "Preventivos_WM_" + m.label
        );
      });
    }

    const btnWmUnits = document.getElementById("btn-xlsx-wm-units");
    if (btnWmUnits) {
      btnWmUnits.addEventListener("click", function () {
        const m = getCurrentMonthData();
        const rows = (m.preventive_And_rubros.wm_units_detail || []).map(function (u) {
          return [u.fecha, u.autobus, u.marca, u.tipo, u.modelo, u.kms, u.folios_str, u.refacciones_count, u.importe_wm];
        });
        window.TallerExport.exportSheetsToExcel(
          [{ name: "Unidades WM", headers: ["Fecha", "Unidad", "Marca", "Tipo", "Modelo", "Kilometraje", "Folios", "Piezas", "Gasto WM ($)"], rows: rows }],
          "Autobuses_WM_" + m.label
        );
      });
    }

    document.getElementById("btn-xlsx-warranties").addEventListener("click", function () {
      const m = getCurrentMonthData();
      const list = getFilteredWarranties(m);
      const rows = list.map(function (a) {
        return [
          a.autobus, a.posicion_mensaje || "", a.marca, a.tipo, a.articulo, a.descripcion,
          a.fecha_actual, a.folio_actual, a.tior_actual,
          a.fecha_anterior, a.folio_anterior, a.tior_anterior,
          a.dias_rendimiento, a.kms_recorridos, a.importe_actual
        ];
      });
      window.TallerExport.exportSheetsToExcel([{
        name: "Garantias",
        headers: ["Unidad", "Estatus", "Marca", "Tipo", "Artículo", "Descripción", "Fecha Actual", "Folio Actual", "Orden Actual", "Fecha Anterior", "Folio Anterior", "Orden Anterior", "Días", "Kms", "Importe"],
        rows: rows,
      }], "Garantias_" + m.label);
    });

    document.getElementById("btn-xlsx-catalog").addEventListener("click", function () {
      const m = getCurrentMonthData();
      const rows = (m.warranties.expensive_catalog || []).map(function (c) {
        return [
          c.articulo, c.descripcion, c.precio_unitario,
          c.ultimo_cargo_fecha, c.ultimo_cargo_autobus, c.ultimo_cargo_marca, c.ultimo_cargo_folio,
          c.piezas_mes, c.importe_mes, c.alertas_garantia_mes
        ];
      });
      window.TallerExport.exportSheetsToExcel([{
        name: "Componentes Alto Costo",
        headers: ["Artículo", "Descripción", "Precio Unit.", "Último Cargo", "Unidad", "Marca", "Folio", "Pzas Mes", "Gasto Mes", "Alertas"],
        rows: rows,
      }], "Componentes_Caros_" + m.label);
    });

    document.getElementById("btn-xlsx-gmec").addEventListener("click", function () {
      const m = getCurrentMonthData();
      const rows = getActiveGmecList(m).map(function (g) { return [g.id, g.nombre, g.movimientos, g.importe]; });
      window.TallerExport.exportSheetsToExcel(
        [{ name: "Grupos Mecanicos", headers: ["ID", "Grupo Mecánico", "Movimientos", "Importe Refacciones"], rows: rows }],
        "Grupos_Mecanicos_" + m.label
      );
    });

    document.getElementById("btn-xlsx-gaut").addEventListener("click", function () {
      const m = getCurrentMonthData();
      const rows = getActiveGautList(m).map(function (g) { return [g.area, g.importe]; });
      window.TallerExport.exportSheetsToExcel(
        [{ name: "Grupos Autonomos", headers: ["Especialidad / Grupo Autónomo", "Importe Refacciones"], rows: rows }],
        "Grupos_Autonomos_" + m.label
      );
    });

    const btnBrandUnits = document.getElementById("btn-xlsx-brand-units");
    if (btnBrandUnits) {
      btnBrandUnits.addEventListener("click", function () {
        const m = getCurrentMonthData();
        const brandMap = m.top_unidades_por_marca || {};
        const sheets = Object.keys(brandMap).map(function (bName) {
          const rows = (brandMap[bName] || []).map(function (u, i) {
            return [
              i + 1, u.autobus, u.submarca, u.tipo, u.modelo, u.ordenes,
              u.ref_importe, u.gpo_mec_principal, u.refaccion_top, u.refaccion_top_importe
            ];
          });
          return {
            name: shortBrandLabel(bName),
            headers: ["#", "Unidad", "Marca/Ruta", "Tipo", "Modelo", "Folios", "Gasto Refacciones ($)", "Grupo Principal", "Refacción Más Costosa", "Importe Refacción"],
            rows: rows,
          };
        });
        window.TallerExport.exportSheetsToExcel(sheets, "Unidades_Refacciones_Por_Marca_" + m.label);
      });
    }

    const btnTeBrands = document.getElementById("btn-xlsx-te-brands");
    if (btnTeBrands) {
      btnTeBrands.addEventListener("click", function () {
        const m = getCurrentMonthData();
        const te = m.taller_externo || {};
        const rows = (te.by_brand || []).map(function (r) {
          return [r.marca, r.ptto, r.real, r.var, r.unidades, r.trabajos];
        });
        window.TallerExport.exportSheetsToExcel(
          [{ name: "Taller Externo Marcas", headers: ["Marca", "Presupuesto", "Real", "Variación", "Unidades", "Trabajos"], rows: rows }],
          "Taller_Externo_Marcas_" + m.label
        );
      });
    }

    const btnTeUnits = document.getElementById("btn-xlsx-te-units");
    if (btnTeUnits) {
      btnTeUnits.addEventListener("click", function () {
        const m = getCurrentMonthData();
        const te = m.taller_externo || {};
        const rows = (te.top_unidades_all || []).map(function (u, i) {
          return [i + 1, u.autobus, u.marca, u.tipo, u.trabajos, u.trabajo_principal, u.importe];
        });
        window.TallerExport.exportSheetsToExcel(
          [{ name: "Unidades Taller Externo", headers: ["#", "Unidad", "Marca", "Tipo", "Trabajos", "Trabajo Principal", "Importe ($)"], rows: rows }],
          "Unidades_Taller_Externo_" + m.label
        );
      });
    }

    document.getElementById("btn-xlsx-pareto").addEventListener("click", function () {
      const m = getCurrentMonthData();
      const data = getParetoDataset(m);
      const rows = data.map(function (d, idx) {
        return [idx + 1, d.key, d.label, d.qty, d.amount, d.share_pct];
      });
      window.TallerExport.exportSheetsToExcel(
        [{ name: "Mayores Consumos", headers: ["#", "Clave", "Descripción", "Piezas/Unidades", "Importe", "% Gasto"], rows: rows }],
        "Mayores_Consumos_" + state.paretoMode + "_" + m.label
      );
    });

    document.getElementById("btn-xlsx-collisions").addEventListener("click", function () {
      const m = getCurrentMonthData();
      const rows = (m.accidents_audit.posibles_golpes_alertas || []).map(function (r) {
        return [r.fecha, r.autobus, r.marca, r.tior, r.folio, r.articulo, r.descripcion, r.cantidad_neta, r.importe_neto];
      });
      window.TallerExport.exportSheetsToExcel(
        [{ name: "Colisiones en Ptto", headers: ["Fecha", "Unidad", "Marca", "Orden", "Folio", "Artículo", "Descripción", "Cantidad", "Importe"], rows: rows }],
        "Colisiones_En_Presupuesto_" + m.label
      );
    });

    document.getElementById("btn-xlsx-bonif").addEventListener("click", function () {
      const m = getCurrentMonthData();
      const rows = (m.accidents_audit.bonificaciones_mes || []).map(function (r) {
        return [r.fecha_bonif, r.autobus, r.marca, r.tior_bonificada, r.folio_bonif, r.articulo, r.descripcion, r.importe_recuperado, r.reclasificado_a_accidente ? "SÍ (" + r.tior_accidente + ")" : "NO"];
      });
      window.TallerExport.exportSheetsToExcel(
        [{ name: "Bonificaciones", headers: ["Fecha", "Unidad", "Marca", "Orden", "Folio", "Artículo", "Descripción", "Bonificado", "Traspaso WJ/WA"], rows: rows }],
        "Bonificaciones_" + m.label
      );
    });

    document.getElementById("btn-xlsx-annual").addEventListener("click", function () {
      const rows = (SUMMARY.annual_comparison || []).map(function (r) {
        return [r.full_label, r.ref_ptto, r.ref_real, r.ref_real - r.ref_ptto, r.preventivo_total, r.unidades_prev_total, r.correctivo_neto, r.imagen_we];
      });
      window.TallerExport.exportSheetsToExcel(
        [{ name: "Resumen Mensual", headers: ["Mes", "Ptto Refacciones", "Real Refacciones", "Variación", "Preventivo WM", "Unidades WM", "Correctivo", "Imagen WE"], rows: rows }],
        "Resumen_Mensual_" + SUMMARY.active_year
      );
    });

    document.getElementById("btn-xlsx-raw-filtered").addEventListener("click", function () {
      ensureRawChunkLoaded(state.monthKey, function () {
        renderRawExplorer();
        const isRR = state.rawSource === "RR";
        window.TallerExport.exportSheetsToExcel(
          [{ name: isRR ? "Refacciones" : "Taller Externo", headers: isRR ? RR_HEADERS : TE_HEADERS, rows: state.rawFilteredCache }],
          (isRR ? "Refacciones_" : "TallerExterno_") + state.monthKey
        );
      });
    });

    document.getElementById("btn-export-month-pack").addEventListener("click", function () {
      const m = getCurrentMonthData();
      const wList = getFilteredWarranties(m).map(function (a) {
        return [a.autobus, a.marca, a.articulo, a.descripcion, a.fecha_actual, a.folio_actual, a.fecha_anterior, a.folio_anterior, a.dias_rendimiento, a.kms_recorridos, a.importe_actual];
      });
      const gRows = getActiveGmecList(m).map(function (g) { return [g.id, g.nombre, g.movimientos, g.importe]; });
      const wmRows = (m.preventive_And_rubros.wm_by_brand || []).map(function (r) {
        return [r.marca, r.unidades_wm, r.unidades_mes_ant || 0, r.promedio_mensual_unidades, r.gasto_wm, r.gasto_mes_ant || 0, r.costo_prom_unidad];
      });
      window.TallerExport.exportSheetsToExcel([
        buildCostoPrimoSheet(m),
        { name: "Preventivos WM", headers: ["Marca", "Unidades Mes", "Mes Ant.", "Prom. Unidades", "Gasto WM", "Gasto Mes Ant.", "Costo / Unidad"], rows: wmRows },
        { name: "Grupos Mecanicos", headers: ["ID", "Grupo Mecánico", "Movimientos", "Importe Refacciones"], rows: gRows },
        { name: "Garantias", headers: ["Unidad", "Marca", "Artículo", "Descripción", "Fecha Actual", "Folio Actual", "Fecha Anterior", "Folio Anterior", "Días", "Kms", "Importe"], rows: wList },
      ], "Resumen_Taller_Veracruz_" + m.label);
    });
  }

  function buildCostoPrimoSheet(m) {
    const rows = [];
    m.brands_table.forEach(function (b) {
      rows.push([
        b.marca, b.ref_ptto, b.ref_real, b.ref_var, Number((b.ref_pct * 100).toFixed(2)),
        b.te_ptto, b.te_real, b.te_var, Number((b.te_pct * 100).toFixed(2)),
        b.mm_ptto, b.mm_real, b.mm_var, Number((b.mm_pct * 100).toFixed(2)),
        b.tot_ptto, b.tot_real, b.tot_var, Number((b.tot_pct * 100).toFixed(2)),
      ]);
      if (b.is_expandable_teper && m.teper_routes) {
        m.teper_routes.forEach(function (rt) {
          rows.push([
            "   -> " + rt.ruta, rt.ref_ptto, rt.ref_real, rt.ref_var, Number((rt.ref_pct * 100).toFixed(2)),
            rt.te_ptto, rt.te_real, rt.te_var, Number((rt.te_pct * 100).toFixed(2)),
            rt.mm_ptto, rt.mm_real, rt.mm_var, Number((rt.mm_pct * 100).toFixed(2)),
            rt.tot_ptto, rt.tot_real, rt.tot_var, Number((rt.tot_pct * 100).toFixed(2)),
          ]);
        });
      }
    });
    return {
      name: "Costo Primo",
      headers: [
        "Marca", "Refacc. Ptto", "Refacc. Real", "Refacc. Var", "Refacc. %Var",
        "T.Ext Ptto", "T.Ext Real", "T.Ext Var", "T.Ext %Var",
        "M.Mayor Ptto", "M.Mayor Real", "M.Mayor Var", "M.Mayor %Var",
        "Total Ptto", "Total Real", "Total Var", "Total %Var",
      ],
      rows: rows,
    };
  }

  function buildForecastSheet(m) {
    const rows = m.brands_table.map(function (b) {
      const fc = b.forecast;
      return [
        b.marca, b.ref_ptto, b.ref_ptto_dia, b.ref_real,
        fc.daily_burn_mean, fc.expected_close, fc.daily_allowance_left,
      ];
    });
    return {
      name: "Proyeccion Mes",
      headers: [
        "Marca", "Ptto Mensual", "Meta al Día", "Real al Día",
        "Gasto Diario Prom.", "Cierre Estimado", "Disponible $/Día Restante",
      ],
      rows: rows,
    };
  }

  function renderActiveTabCharts() {
    const m = getCurrentMonthData();
    if (state.activeTab === "tab-costo-primo") {
      renderCpBrandsChart(m);
      renderFanChart(m);
      renderAnnualBudgetChart();
    } else if (state.activeTab === "tab-preventivos") {
      renderPreventiveCharts(m);
    } else if (state.activeTab === "tab-grupos-pareto") {
      renderGruposCharts(m);
      renderTopUnitsByBrandSection(m);
      renderParetoSection(m);
    } else if (state.activeTab === "tab-taller-ext") {
      renderTallerExternoCharts(m);
    } else if (state.activeTab === "tab-garantias") {
      renderWarrantiesChart(m);
    }
  }

  function renderAll() {
    const m = getCurrentMonthData();
    renderTabCostoPrimo(m);
    renderTabPreventivos(m);
    renderTabGruposPareto(m);
    renderTabTallerExterno(m);
    renderTabGarantias(m);
    renderTabAccidentes(m);
    if (state.activeTab === "tab-reportes-base") {
      ensureRawChunkLoaded(state.monthKey, renderRawExplorer);
    }
  }

  initHeader();
  renderAll();
})();
