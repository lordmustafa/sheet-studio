/* SheetStudio v2 — Smart Single-Sheet Interactive Dashboard UI
 * Renders #tabDashboard inside every sheet page:
 *  - Top Action Bar (filtered counter, Sync Table Filters, Clear Filters, Add Chart Widget, Save Dashboard as Sheet)
 *  - Live Interactive Slicers Bar (Search, clickable multi-select category pills with live counts, date & numeric range, active filter chips)
 *  - Smart Ranked KPI Cards Grid
 *  - Auto-Generated Smart Insights Strip (click to apply filter_hint!)
 *  - 2-Column Interactive Multi-Chart Grid (all 12 chart types, inline controls, PNG export, click-to-cross-filter!)
 *  - Save Dashboard as Sheet (scope: "sheet") with 1-click Open Sheet or Export XLSX!
 */

window.SmartDashboardUI = (function () {
  const sheetDashboards = {};
  let activeMountedSheet = null;
  let loadSeq = 0;

  const ALL_CHART_TYPES = [
    { id: "bar", i18nKey: "chartBar" },
    { id: "hbar", i18nKey: "chartHBar" },
    { id: "line", i18nKey: "chartLine" },
    { id: "area", i18nKey: "chartArea" },
    { id: "donut", i18nKey: "chartDonut" },
    { id: "pie", i18nKey: "chartPie" },
    { id: "scatter", i18nKey: "chartScatter" },
    { id: "stacked_bar", i18nKey: "chartStackedBar" },
    { id: "grouped_bar", i18nKey: "chartGroupedBar" },
    { id: "histogram", i18nKey: "chartHistogram" },
    { id: "funnel", i18nKey: "chartFunnel" },
    { id: "radar", i18nKey: "chartRadar" },
  ];

  function getDashState(sheetName) {
    if (!sheetDashboards[sheetName]) {
      sheetDashboards[sheetName] = {
        search: "",
        filters: [],
        filter_logic: "and",
        slicers: {},
        date_range: null,
        numeric_range: null,
        chart_specs: [],
        lastData: null,
        chartInstances: {},
        nextWidgetNum: 5,
      };
    }
    return sheetDashboards[sheetName];
  }

  function resetAll() {
    Object.keys(sheetDashboards).forEach((k) => delete sheetDashboards[k]);
    activeMountedSheet = null;
    loadSeq += 1;
  }

  function resetSheet(sheetName) {
    delete sheetDashboards[sheetName];
    if (activeMountedSheet === sheetName) activeMountedSheet = null;
  }

  function hasActiveFilters(dState) {
    const hasSlicers = Object.values(dState.slicers || {}).some((arr) => Array.isArray(arr) && arr.length > 0);
    const hasDate = Boolean(dState.date_range && (dState.date_range.from || dState.date_range.to));
    const hasNum = Boolean(
      dState.numeric_range &&
        ((dState.numeric_range.min !== null && dState.numeric_range.min !== "") ||
          (dState.numeric_range.max !== null && dState.numeric_range.max !== ""))
    );
    return Boolean((dState.search || "").trim() || (dState.filters && dState.filters.length) || hasSlicers || hasDate || hasNum);
  }

  function toggleSlicerValue(dState, column, value) {
    if (!column) return;
    const strVal = String(value);
    const cur = Array.isArray(dState.slicers[column]) ? [...dState.slicers[column]] : [];
    const idx = cur.indexOf(strVal);
    if (idx >= 0) cur.splice(idx, 1);
    else cur.push(strVal);

    if (cur.length === 0) delete dState.slicers[column];
    else dState.slicers[column] = cur;
  }

  function mount(sheetName) {
    const app = window.SheetStudioApp;
    const panel = document.getElementById("tabDashboard");
    if (!app || !panel || !sheetName) return;
    activeMountedSheet = sheetName;
    const dState = getDashState(sheetName);
    const { t, escapeHtml, svgIcon } = app;

    panel.innerHTML = `
      <div class="sd-shell">
        <!-- Top Action Bar -->
        <div class="sd-action-bar">
          <div class="sd-counter-wrap">
            <span id="sdRowCounterPill" class="sd-counter-pill">—</span>
            <div class="sd-ratio-track"><div id="sdRatioFill" class="sd-ratio-fill" style="width:100%;"></div></div>
          </div>
          <div class="sd-action-btns">
            <button type="button" id="sdSyncFiltersBtn" class="btn btn-secondary btn-sm">
              ${svgIcon("filter", 14)}
              <span>${escapeHtml(t("sdSyncFilters"))}</span>
            </button>
            <button type="button" id="sdClearFiltersBtn" class="btn btn-ghost btn-sm">
              <span>${escapeHtml(t("sdClearFilters"))}</span>
            </button>
            <button type="button" id="sdAddWidgetBtn" class="btn btn-secondary btn-sm">
              ${svgIcon("plus", 14)}
              <span>${escapeHtml(t("sdAddChart"))}</span>
            </button>
            <button type="button" id="sdSaveSheetBtn" class="btn btn-primary btn-sm">
              ${svgIcon("layers", 14)}
              <span>${escapeHtml(t("sdSaveAsSheet"))}</span>
            </button>
          </div>
        </div>

        <!-- Live Interactive Slicers Bar -->
        <div class="card sd-slicers-card">
          <div class="sd-slicers-top">
            <div class="search-box sd-search-box">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
              <input id="sdSearchInput" type="search" value="${escapeHtml(dState.search || "")}" placeholder="${escapeHtml(t("sdSearchPh"))}" />
            </div>
            <div id="sdRangeControls" class="sd-range-controls"></div>
          </div>
          <div id="sdCategorySlicers" class="sd-category-slicers"></div>
          <div id="sdActiveChips" class="active-filters hidden"></div>
        </div>

        <!-- Smart Ranked KPI Cards Grid -->
        <div id="sdKpisGrid" class="kpi-grid sd-kpis-grid"></div>

        <!-- Auto-Generated Smart Insights Strip -->
        <div id="sdInsightsWrap" class="sd-insights-wrap hidden"></div>

        <!-- Interactive Multi-Chart Dashboard Grid -->
        <div class="sd-charts-header-tip">
          <span class="muted-text">${svgIcon("spark", 14)} ${escapeHtml(t("sdCrossFilterTip"))}</span>
        </div>
        <div id="sdChartsGrid" class="sd-charts-grid"></div>
      </div>
    `;

    // Wire persistent header actions
    let searchTimer = null;
    const searchInp = panel.querySelector("#sdSearchInput");
    searchInp.addEventListener("input", () => {
      dState.search = searchInp.value;
      clearTimeout(searchTimer);
      searchTimer = setTimeout(() => fetchAndRender(sheetName), 220);
    });

    panel.querySelector("#sdSyncFiltersBtn").addEventListener("click", () => {
      const tableState = app.getSheetState(sheetName);
      dState.search = tableState.search || "";
      dState.filters = (tableState.filters || []).map((f) => ({ ...f }));
      dState.filter_logic = tableState.filterLogic || "and";
      searchInp.value = dState.search;
      const cnt = dState.filters.length + (dState.search.trim() ? 1 : 0);
      app.showToast(t("sdSyncedToast", { count: cnt }));
      fetchAndRender(sheetName);
    });

    panel.querySelector("#sdClearFiltersBtn").addEventListener("click", () => {
      dState.search = "";
      dState.filters = [];
      dState.slicers = {};
      dState.date_range = null;
      dState.numeric_range = null;
      searchInp.value = "";
      app.showToast(t("sdClearedToast"));
      fetchAndRender(sheetName);
    });

    panel.querySelector("#sdAddWidgetBtn").addEventListener("click", () => {
      const meta = app.getSheetMeta(sheetName);
      if (!meta || !meta.columns.length) return;
      const numCols = meta.numeric_columns || [];
      const catCols = meta.columns.filter((c) => !numCols.includes(c));
      const usedTypes = new Set(dState.chart_specs.map((c) => c.type));
      const candidateTypes = ["bar", "donut", "hbar", "area", "funnel", "pie", "histogram", "radar", "stacked_bar", "scatter"];
      const nextType = candidateTypes.find((tp) => !usedTypes.has(tp)) || "bar";
      const xCol =
        nextType === "histogram" || nextType === "scatter"
          ? numCols[0] || meta.columns[0]
          : catCols[dState.chart_specs.length % Math.max(1, catCols.length)] || meta.recommended_group_col || meta.columns[0];
      const yCol =
        nextType === "scatter"
          ? numCols[1] || numCols[0] || meta.columns[0]
          : meta.recommended_value_col || numCols[0] || "";
      const seriesCol =
        nextType === "stacked_bar" || nextType === "grouped_bar"
          ? catCols.find((c) => c !== xCol) || ""
          : "";

      dState.nextWidgetNum += 1;
      dState.chart_specs.push({
        id: `w_${Date.now()}_${dState.nextWidgetNum}`,
        title: "",
        type: nextType,
        x_col: xCol,
        y_col: yCol,
        series_col: seriesCol,
        agg: yCol ? "sum" : "count",
        limit: 12,
      });
      fetchAndRender(sheetName);
    });

    panel.querySelector("#sdSaveSheetBtn").addEventListener("click", () => openSaveSheetDashboardModal(sheetName));

    fetchAndRender(sheetName);
  }

  async function fetchAndRender(sheetName) {
    const app = window.SheetStudioApp;
    const panel = document.getElementById("tabDashboard");
    if (!app || !panel || !sheetName) return;
    const dState = getDashState(sheetName);
    const seq = ++loadSeq;

    // Clean null/empty ranges for payload
    const dateRangePayload =
      dState.date_range && (dState.date_range.from || dState.date_range.to)
        ? {
            column: dState.date_range.column,
            from: dState.date_range.from || null,
            to: dState.date_range.to || null,
          }
        : null;

    const numRangePayload =
      dState.numeric_range &&
      ((dState.numeric_range.min !== null && dState.numeric_range.min !== "") ||
        (dState.numeric_range.max !== null && dState.numeric_range.max !== ""))
        ? {
            column: dState.numeric_range.column,
            min: dState.numeric_range.min !== null && dState.numeric_range.min !== "" ? Number(dState.numeric_range.min) : null,
            max: dState.numeric_range.max !== null && dState.numeric_range.max !== "" ? Number(dState.numeric_range.max) : null,
          }
        : null;

    try {
      const data = await app.api(`/api/sheet/${encodeURIComponent(sheetName)}/smart-dashboard`, {
        method: "POST",
        body: {
          search: dState.search || "",
          filters: dState.filters || [],
          filter_logic: dState.filter_logic || "and",
          slicers: dState.slicers || {},
          date_range: dateRangePayload,
          numeric_range: numRangePayload,
          chart_specs: dState.chart_specs && dState.chart_specs.length ? dState.chart_specs : [],
          lang: app.state.lang,
        },
      });

      if (seq !== loadSeq || activeMountedSheet !== sheetName || app.state.activeSheet !== sheetName) return;

      dState.lastData = data;
      // Hydrate editable chart_specs from auto-generated charts on first load
      if (!dState.chart_specs.length && Array.isArray(data.charts) && data.charts.length) {
        dState.chart_specs = data.charts.map((c, idx) => ({
          id: c.id || `c_${idx + 1}`,
          title: "",
          type: c.type || "bar",
          x_col: c.x_col || "",
          y_col: c.y_col || "",
          series_col: c.series_col || "",
          agg: c.agg || (c.y_col ? "sum" : "count"),
          limit: 12,
        }));
      }

      renderDashboardSections(panel, sheetName, data, dState);
    } catch (err) {
      if (seq !== loadSeq) return;
      app.showToast(err.message, "error");
    }
  }

  function renderDashboardSections(panel, sheetName, data, dState) {
    const app = window.SheetStudioApp;
    const { state, t, escapeHtml, fmtNum, svgIcon, getSheetMeta, formatMetricDisplay } = app;
    const ar = state.lang === "ar";
    const meta = getSheetMeta(sheetName);

    // 1) Top Row Counter Pill & Filter Ratio
    const total = data.total_rows ?? 0;
    const filtered = data.filtered_rows ?? 0;
    const pct = data.filter_ratio_pct != null ? Math.round(data.filter_ratio_pct * 10) / 10 : total > 0 ? Math.round((filtered / total) * 1000) / 10 : 0;
    const counterEl = panel.querySelector("#sdRowCounterPill");
    if (counterEl) {
      counterEl.textContent = t("sdShowingCount", {
        filtered: filtered.toLocaleString(),
        total: total.toLocaleString(),
        pct,
      });
    }
    const ratioEl = panel.querySelector("#sdRatioFill");
    if (ratioEl) ratioEl.style.width = `${Math.min(100, Math.max(0, pct))}%`;

    const clearBtn = panel.querySelector("#sdClearFiltersBtn");
    if (clearBtn) clearBtn.disabled = !hasActiveFilters(dState);

    // 2) Range Controls (Date Slicer + Numeric Slicer)
    const rangeBox = panel.querySelector("#sdRangeControls");
    if (rangeBox) {
      let rangeHtml = "";
      if (data.date_slicer && data.date_slicer.column) {
        const dc = data.date_slicer.column;
        const curFrom = dState.date_range && dState.date_range.column === dc ? dState.date_range.from || "" : "";
        const curTo = dState.date_range && dState.date_range.column === dc ? dState.date_range.to || "" : "";
        rangeHtml += `
          <div class="sd-range-group">
            <span class="sd-range-label">${escapeHtml(dc)}:</span>
            <input type="date" id="sdDateFrom" class="input sd-mini-input" value="${escapeHtml(curFrom)}" min="${escapeHtml(data.date_slicer.min || "")}" max="${escapeHtml(data.date_slicer.max || "")}" title="${escapeHtml(t("sdFrom"))}" />
            <span class="muted-text">–</span>
            <input type="date" id="sdDateTo" class="input sd-mini-input" value="${escapeHtml(curTo)}" min="${escapeHtml(data.date_slicer.min || "")}" max="${escapeHtml(data.date_slicer.max || "")}" title="${escapeHtml(t("sdTo"))}" />
          </div>
        `;
      }
      if (data.numeric_slicer && data.numeric_slicer.column) {
        const nc = data.numeric_slicer.column;
        const curMin = dState.numeric_range && dState.numeric_range.column === nc && dState.numeric_range.min != null ? dState.numeric_range.min : "";
        const curMax = dState.numeric_range && dState.numeric_range.column === nc && dState.numeric_range.max != null ? dState.numeric_range.max : "";
        rangeHtml += `
          <div class="sd-range-group">
            <span class="sd-range-label">${escapeHtml(nc)}:</span>
            <input type="number" step="any" id="sdNumMin" class="input sd-mini-input sd-num-input" value="${escapeHtml(curMin)}" placeholder="${escapeHtml(t("sdMin"))} (${fmtNum(data.numeric_slicer.min)})" />
            <span class="muted-text">–</span>
            <input type="number" step="any" id="sdNumMax" class="input sd-mini-input sd-num-input" value="${escapeHtml(curMax)}" placeholder="${escapeHtml(t("sdMax"))} (${fmtNum(data.numeric_slicer.max)})" />
          </div>
        `;
      }
      rangeBox.innerHTML = rangeHtml;

      const dFrom = rangeBox.querySelector("#sdDateFrom");
      const dTo = rangeBox.querySelector("#sdDateTo");
      if (dFrom && dTo && data.date_slicer) {
        const onDateChange = () => {
          const from = dFrom.value || null;
          const to = dTo.value || null;
          dState.date_range = from || to ? { column: data.date_slicer.column, from, to } : null;
          fetchAndRender(sheetName);
        };
        dFrom.addEventListener("change", onDateChange);
        dTo.addEventListener("change", onDateChange);
      }

      const nMin = rangeBox.querySelector("#sdNumMin");
      const nMax = rangeBox.querySelector("#sdNumMax");
      if (nMin && nMax && data.numeric_slicer) {
        let numTimer = null;
        const onNumInput = () => {
          clearTimeout(numTimer);
          numTimer = setTimeout(() => {
            const minV = nMin.value.trim() !== "" ? Number(nMin.value) : null;
            const maxV = nMax.value.trim() !== "" ? Number(nMax.value) : null;
            dState.numeric_range = minV !== null || maxV !== null ? { column: data.numeric_slicer.column, min: minV, max: maxV } : null;
            fetchAndRender(sheetName);
          }, 300);
        };
        nMin.addEventListener("change", onNumInput);
        nMax.addEventListener("change", onNumInput);
      }
    }

    // 3) Clickable Multi-Select Category Slicer Pills
    const catBox = panel.querySelector("#sdCategorySlicers");
    const slicerDefs = data.slicer_defs || [];
    if (catBox) {
      if (!slicerDefs.length) {
        catBox.innerHTML = "";
      } else {
        catBox.innerHTML = slicerDefs
          .map((sd) => {
            const selectedSet = new Set(dState.slicers[sd.column] || []);
            const pills = (sd.options || [])
              .slice(0, 14)
              .map((opt) => {
                const isSel = opt.selected || selectedSet.has(String(opt.value));
                return `
                  <button type="button" class="sd-slicer-pill ${isSel ? "active" : ""}" data-slicer-col="${escapeHtml(sd.column)}" data-slicer-val="${escapeHtml(opt.value)}">
                    <span>${escapeHtml(opt.value)}</span>
                    <span class="sd-pill-cnt">${opt.count ?? 0}</span>
                  </button>
                `;
              })
              .join("");
            return `
              <div class="sd-slicer-group">
                <span class="sd-slicer-col-name">${escapeHtml(sd.column)}</span>
                <div class="sd-slicer-pills">${pills}</div>
              </div>
            `;
          })
          .join("");

        catBox.querySelectorAll(".sd-slicer-pill").forEach((pill) => {
          pill.addEventListener("click", () => {
            toggleSlicerValue(dState, pill.dataset.slicerCol, pill.dataset.slicerVal);
            fetchAndRender(sheetName);
          });
        });
      }
    }

    // 4) Active Filter Chips
    const chipsBar = panel.querySelector("#sdActiveChips");
    if (chipsBar) {
      const chips = [];
      if ((dState.search || "").trim()) {
        chips.push({ kind: "search", label: `${ar ? "بحث" : "Search"}: ${dState.search.trim()}` });
      }
      (dState.filters || []).forEach((f, idx) => {
        chips.push({ kind: "filter", idx, label: `${f.column} ${f.op} ${f.value ?? ""}` });
      });
      Object.entries(dState.slicers || {}).forEach(([col, vals]) => {
        (vals || []).forEach((v) => {
          chips.push({ kind: "slicer", col, val: v, label: `${col}: ${v}` });
        });
      });
      if (dState.date_range && (dState.date_range.from || dState.date_range.to)) {
        chips.push({
          kind: "date",
          label: `${dState.date_range.column}: ${dState.date_range.from || "…"} → ${dState.date_range.to || "…"}`,
        });
      }
      if (dState.numeric_range && (dState.numeric_range.min != null || dState.numeric_range.max != null)) {
        chips.push({
          kind: "num",
          label: `${dState.numeric_range.column}: ${dState.numeric_range.min != null ? fmtNum(dState.numeric_range.min) : "…"} .. ${dState.numeric_range.max != null ? fmtNum(dState.numeric_range.max) : "…"}`,
        });
      }

      if (!chips.length) {
        chipsBar.classList.add("hidden");
        chipsBar.innerHTML = "";
      } else {
        chipsBar.classList.remove("hidden");
        chipsBar.innerHTML = "";
        chips.forEach((ch) => {
          const el = document.createElement("span");
          el.className = "filter-chip";
          el.innerHTML = `<span><bdi>${escapeHtml(ch.label)}</bdi></span><button type="button" aria-label="Remove">×</button>`;
          el.querySelector("button").addEventListener("click", () => {
            if (ch.kind === "search") {
              dState.search = "";
              const inp = panel.querySelector("#sdSearchInput");
              if (inp) inp.value = "";
            } else if (ch.kind === "filter") {
              dState.filters.splice(ch.idx, 1);
            } else if (ch.kind === "slicer") {
              toggleSlicerValue(dState, ch.col, ch.val);
            } else if (ch.kind === "date") {
              dState.date_range = null;
            } else if (ch.kind === "num") {
              dState.numeric_range = null;
            }
            fetchAndRender(sheetName);
          });
          chipsBar.appendChild(el);
        });
      }
    }

    // 5) Smart Ranked KPI Cards Grid
    const kpiGrid = panel.querySelector("#sdKpisGrid");
    if (kpiGrid) {
      const kpis = data.kpis || [];
      kpiGrid.innerHTML = kpis
        .map((k) => {
          const lbl = ar ? k.label_ar || k.label_en : k.label_en || k.label_ar;
          const sub = ar ? k.sub_ar || k.sub_en : k.sub_en || k.sub_ar;
          const valDisplay =
            k.formatted != null && String(k.formatted) !== ""
              ? k.formatted
              : k.column
                ? formatMetricDisplay(k.value, k.column, meta)
                : fmtNum(k.value);
          const tone = k.tone || "emerald";
          return `
            <div class="kpi-card sd-kpi-card tone-${escapeHtml(tone)}">
              <span class="kpi-label">${escapeHtml(lbl || "")}</span>
              <span class="kpi-value">${escapeHtml(String(valDisplay))}</span>
              <span class="kpi-sub">${escapeHtml(sub || "")}</span>
            </div>
          `;
        })
        .join("");
    }

    // 6) Auto-Generated Smart Insights Strip
    const insightsWrap = panel.querySelector("#sdInsightsWrap");
    const insights = data.insights || [];
    if (insightsWrap) {
      if (!insights.length) {
        insightsWrap.classList.add("hidden");
        insightsWrap.innerHTML = "";
      } else {
        insightsWrap.classList.remove("hidden");
        insightsWrap.innerHTML = `
          <div class="sd-insights-head">
            <span>${svgIcon("spark", 15)} ${escapeHtml(t("sdInsightsTitle"))}</span>
          </div>
          <div class="sd-insights-strip">
            ${insights
              .map((ins, i) => {
                const sev = String(ins.severity || "info").toLowerCase();
                const title = ar ? ins.title_ar || ins.title_en : ins.title_en || ins.title_ar;
                const detail = ar ? ins.detail_ar || ins.detail_en : ins.detail_en || ins.detail_ar;
                const clickable = Boolean(ins.filter_hint && ins.filter_hint.column && ins.filter_hint.value != null);
                return `
                  <button type="button" class="sd-insight-card ${escapeHtml(sev)} ${clickable ? "clickable" : ""}" data-ins-idx="${i}" ${clickable ? "" : "disabled"}>
                    <div class="sd-insight-top">
                      <span class="ca-sev-dot ${escapeHtml(sev)}"></span>
                      <strong>${escapeHtml(title || "")}</strong>
                      ${clickable ? `<span class="sd-insight-cta">${escapeHtml(t("sdClickInsightHint"))}</span>` : ""}
                    </div>
                    <p>${escapeHtml(detail || "")}</p>
                  </button>
                `;
              })
              .join("")}
          </div>
        `;

        insightsWrap.querySelectorAll(".sd-insight-card.clickable").forEach((btn) => {
          btn.addEventListener("click", () => {
            const ins = insights[Number(btn.dataset.insIdx)];
            if (!ins || !ins.filter_hint) return;
            toggleSlicerValue(dState, ins.filter_hint.column, ins.filter_hint.value);
            fetchAndRender(sheetName);
          });
        });
      }
    }

    // 7) Multi-Chart Interactive Dashboard Grid
    renderChartsGrid(panel, sheetName, data, dState, meta);
  }

  function renderChartsGrid(panel, sheetName, data, dState, meta) {
    const app = window.SheetStudioApp;
    const { state, t, escapeHtml, fmtNum, svgIcon, formatMetricDisplay } = app;
    const ar = state.lang === "ar";
    const grid = panel.querySelector("#sdChartsGrid");
    if (!grid) return;

    const allCols = (meta && meta.columns) || [];
    const numCols = (meta && meta.numeric_columns) || [];
    const charts = data.charts || [];
    dState.chartInstances = {};

    if (!charts.length) {
      grid.innerHTML = `<div class="card" style="grid-column:1/-1;text-align:center;padding:30px;" class="muted-text">${ar ? "اضغط «إضافة جارت» لإنشاء أول رسم في الداشبورد" : "Click 'Add Chart Widget' to add a chart"}</div>`;
      return;
    }

    grid.innerHTML = "";

    charts.forEach((ch, idx) => {
      const spec = dState.chart_specs[idx] || {
        id: ch.id || `c_${idx + 1}`,
        type: ch.type || "bar",
        x_col: ch.x_col || allCols[0] || "",
        y_col: ch.y_col || "",
        series_col: ch.series_col || "",
        agg: ch.agg || "sum",
        limit: 12,
      };
      if (!dState.chart_specs[idx]) dState.chart_specs[idx] = spec;

      const cType = spec.type || ch.type || "bar";
      const isMulti = cType === "stacked_bar" || cType === "grouped_bar";
      const isScatter = cType === "scatter";
      const isHist = cType === "histogram";
      const title = ar ? ch.title_ar || ch.title_en || `${spec.x_col}` : ch.title_en || ch.title_ar || `${spec.x_col}`;
      const activeSlicerVals = (dState.slicers || {})[spec.x_col] || [];
      const activeLabel = activeSlicerVals.length === 1 ? activeSlicerVals[0] : null;

      const card = document.createElement("div");
      card.className = "card sd-widget-card";
      card.innerHTML = `
        <div class="sd-widget-head">
          <div class="sd-widget-title-wrap">
            <h4 class="sd-widget-title">${escapeHtml(title)}</h4>
            ${
              ch.grand_total != null && !isScatter && !isHist
                ? `<span class="meta-pill">${escapeHtml(spec.y_col && spec.agg !== "count" ? formatMetricDisplay(ch.grand_total, spec.y_col, meta) : fmtNum(ch.grand_total))}</span>`
                : ""
            }
            ${
              activeSlicerVals.length
                ? `<button type="button" class="sd-xfilter-badge" title="${ar ? "مسح تصفية هذا الرسم" : "Clear cross-filter"}">⚡ ${activeSlicerVals.length} ×</button>`
                : ""
            }
          </div>
          <div class="sd-widget-head-actions">
            <button type="button" class="icon-btn-sm sd-dl-png" title="${escapeHtml(t("downloadPng"))}">${svgIcon("download", 14)}</button>
            <button type="button" class="icon-btn-sm danger sd-rm-widget" title="${escapeHtml(t("sdRemoveWidget"))}">${svgIcon("trash", 14)}</button>
          </div>
        </div>

        <div class="sd-widget-controls">
          <select class="select-sm sd-w-type" title="${escapeHtml(t("chartType"))}">
            ${ALL_CHART_TYPES.map((ct) => `<option value="${ct.id}" ${cType === ct.id ? "selected" : ""}>${escapeHtml(t(ct.i18nKey))}</option>`).join("")}
          </select>
          <select class="select-sm sd-w-x" title="${escapeHtml(t("chartXAxis"))}">
            ${allCols.map((c) => `<option value="${escapeHtml(c)}" ${spec.x_col === c ? "selected" : ""}>${escapeHtml(c)}</option>`).join("")}
          </select>
          <select class="select-sm sd-w-series ${isMulti ? "" : "hidden"}" title="${escapeHtml(t("chartSeries"))}">
            <option value="">${ar ? "— سلسلة —" : "— Series —"}</option>
            ${allCols.map((c) => `<option value="${escapeHtml(c)}" ${spec.series_col === c ? "selected" : ""}>${escapeHtml(c)}</option>`).join("")}
          </select>
          <select class="select-sm sd-w-agg ${isScatter || isHist ? "hidden" : ""}" title="${escapeHtml(t("aggregationOp"))}">
            <option value="sum" ${spec.agg === "sum" ? "selected" : ""}>SUM</option>
            <option value="avg" ${spec.agg === "avg" ? "selected" : ""}>AVG</option>
            <option value="count" ${spec.agg === "count" ? "selected" : ""}>COUNT</option>
            <option value="max" ${spec.agg === "max" ? "selected" : ""}>MAX</option>
            <option value="min" ${spec.agg === "min" ? "selected" : ""}>MIN</option>
          </select>
          <select class="select-sm sd-w-y ${isHist ? "hidden" : ""}" title="${escapeHtml(t("chartYAxis"))}" ${!isScatter && spec.agg === "count" ? "disabled" : ""}>
            ${(numCols.length ? numCols : allCols).map((c) => `<option value="${escapeHtml(c)}" ${spec.y_col === c ? "selected" : ""}>${escapeHtml(c)}</option>`).join("")}
          </select>
        </div>

        <div class="chart-box sd-widget-chart"></div>
      `;

      grid.appendChild(card);

      // Clear cross-filter badge
      const xfBadge = card.querySelector(".sd-xfilter-badge");
      if (xfBadge) {
        xfBadge.addEventListener("click", () => {
          delete dState.slicers[spec.x_col];
          fetchAndRender(sheetName);
        });
      }

      // Inline widget controls (only 'change')
      const typeSel = card.querySelector(".sd-w-type");
      const xSel = card.querySelector(".sd-w-x");
      const sSel = card.querySelector(".sd-w-series");
      const aggSel = card.querySelector(".sd-w-agg");
      const ySel = card.querySelector(".sd-w-y");

      typeSel.addEventListener("change", () => {
        spec.type = typeSel.value;
        if (spec.type === "histogram") {
          if (numCols.length && !numCols.includes(spec.x_col)) spec.x_col = numCols[0];
          spec.y_col = spec.x_col;
        } else if (spec.type === "scatter") {
          if (numCols.length && !numCols.includes(spec.x_col)) spec.x_col = numCols[0];
          if (numCols.length > 1 && (!spec.y_col || spec.y_col === spec.x_col)) {
            spec.y_col = numCols.find((c) => c !== spec.x_col) || numCols[0];
          }
        } else if ((spec.type === "stacked_bar" || spec.type === "grouped_bar") && !spec.series_col) {
          const catAlt = allCols.find((c) => !numCols.includes(c) && c !== spec.x_col);
          if (catAlt) spec.series_col = catAlt;
        }
        fetchAndRender(sheetName);
      });

      xSel.addEventListener("change", () => {
        spec.x_col = xSel.value;
        if (spec.type === "histogram") spec.y_col = spec.x_col;
        fetchAndRender(sheetName);
      });

      sSel.addEventListener("change", () => {
        spec.series_col = sSel.value;
        fetchAndRender(sheetName);
      });

      aggSel.addEventListener("change", () => {
        spec.agg = aggSel.value;
        fetchAndRender(sheetName);
      });

      ySel.addEventListener("change", () => {
        spec.y_col = ySel.value;
        fetchAndRender(sheetName);
      });

      // Remove widget
      card.querySelector(".sd-rm-widget").addEventListener("click", () => {
        dState.chart_specs.splice(idx, 1);
        if (!dState.chart_specs.length) {
          // Keep at least empty state cleanly without re-seeding unless requested
          grid.innerHTML = `<div class="card" style="grid-column:1/-1;text-align:center;padding:30px;">${ar ? "تم حذف الرسوم — اضغط «إضافة جارت» لإضافة رسم جديد" : "All widgets removed — click 'Add Chart Widget'"}</div>`;
          return;
        }
        fetchAndRender(sheetName);
      });

      // Render Canvas Chart via ExcelCharts
      const chartBox = card.querySelector(".sd-widget-chart");
      const formatValue =
        spec.y_col && !isHist && spec.agg !== "count"
          ? (v) => formatMetricDisplay(v, spec.y_col, meta)
          : undefined;

      const handle = window.ExcelCharts
        ? window.ExcelCharts.render(chartBox, {
            type: ch.type || cType,
            items: ch.items || [],
            labels: ch.labels || [],
            series: ch.series || [],
            points: ch.points || [],
            bins: ch.bins || [],
            title,
            xLabel: ch.x_label || spec.x_col,
            yLabel: ch.y_label || spec.y_col,
            formatValue,
            activeLabel,
            onSelect: (payload) => {
              if (!payload) return;
              if (cType === "histogram" && payload.min != null && payload.max != null) {
                const same =
                  dState.numeric_range &&
                  dState.numeric_range.column === spec.x_col &&
                  dState.numeric_range.min === payload.min &&
                  dState.numeric_range.max === payload.max;
                dState.numeric_range = same ? null : { column: spec.x_col, min: payload.min, max: payload.max };
                fetchAndRender(sheetName);
              } else if (payload.label != null && spec.x_col) {
                toggleSlicerValue(dState, spec.x_col, payload.label);
                fetchAndRender(sheetName);
              }
            },
          })
        : null;

      dState.chartInstances[spec.id] = handle;

      card.querySelector(".sd-dl-png").addEventListener("click", () => {
        if (handle && typeof handle.downloadPng === "function") {
          handle.downloadPng(`${sheetName}_${spec.type}_${idx + 1}.png`, title);
        }
      });
    });
  }

  function rerenderCharts() {
    const app = window.SheetStudioApp;
    const panel = document.getElementById("tabDashboard");
    if (!app || !panel || !activeMountedSheet) return;
    const dState = sheetDashboards[activeMountedSheet];
    if (!dState || !dState.lastData) return;
    renderChartsGrid(panel, activeMountedSheet, dState.lastData, dState, app.getSheetMeta(activeMountedSheet));
  }

  function openSaveSheetDashboardModal(sheetName) {
    const app = window.SheetStudioApp;
    if (!app) return;
    const { state, t, api, escapeHtml, showToast, openModal, refreshAfterWorkbookMutation, openSheet, triggerSheetExport } = app;
    const dState = getDashState(sheetName);
    const ar = state.lang === "ar";
    const defaultName = (ar ? `لوحة_${sheetName}` : `Dash_${sheetName}`).slice(0, 31);
    const defaultTitle = ar ? `لوحة معلومات ${sheetName}` : `${sheetName} Smart Dashboard`;

    openModal({
      title: t("sdSaveModalTitle"),
      bodyHtml: `
        <div class="form-group">
          <label for="sdSaveNameInp">${escapeHtml(t("sdSaveSheetName"))}</label>
          <input id="sdSaveNameInp" class="input" maxlength="31" value="${escapeHtml(defaultName)}" />
        </div>
        <div class="form-group">
          <label for="sdSaveTitleInp">${escapeHtml(t("sdSaveReportTitle"))}</label>
          <input id="sdSaveTitleInp" class="input" value="${escapeHtml(defaultTitle)}" />
        </div>
        <label class="toggle-row">
          <span class="toggle-row-text">
            <span class="toggle-row-title">${escapeHtml(t("sdReplaceExisting"))}</span>
          </span>
          <span class="toggle-switch">
            <input type="checkbox" id="sdSaveReplaceChk" />
            <span class="toggle-slider"></span>
          </span>
        </label>
        <div class="live-preview-box">
          <div class="muted-text" style="font-size:12px;">${escapeHtml(t("sdSaveNote"))}</div>
        </div>
      `,
      footerButtons: [
        { label: t("cancel"), variant: "btn-ghost", onClick: (c) => c() },
        {
          label: t("sdSaveAsSheet"),
          variant: "btn-primary",
          onClick: async (close) => {
            const dashboard_sheet_name = (document.getElementById("sdSaveNameInp").value || "").trim() || defaultName;
            const title = (document.getElementById("sdSaveTitleInp").value || "").trim() || defaultTitle;
            const replace_existing = Boolean(document.getElementById("sdSaveReplaceChk").checked);

            try {
              const res = await api("/api/dashboards/save-as-sheet", {
                method: "POST",
                body: {
                  scope: "sheet",
                  sheet_name: sheetName,
                  dashboard_sheet_name,
                  title,
                  lang: state.lang,
                  replace_existing,
                  search: dState.search || "",
                  filters: dState.filters || [],
                  filter_logic: dState.filter_logic || "and",
                  slicers: dState.slicers || {},
                  date_range: dState.date_range,
                  numeric_range: dState.numeric_range,
                  chart_specs: dState.chart_specs || [],
                },
              });
              close();
              refreshAfterWorkbookMutation(res.workbook, { refreshView: false });
              showToast(
                t("sdSavedToast", {
                  name: res.dashboard_sheet_name,
                  widgets: res.widgets_count ?? 0,
                })
              );
              // Offer 1-click Open Sheet or Export XLSX right away!
              openModal({
                title: ar ? "تم حفظ الداشبورد بنجاح!" : "Dashboard Saved as Sheet!",
                bodyHtml: `
                  <div class="sd-saved-success-box">
                    <div class="sd-saved-badge">✓</div>
                    <div>
                      <strong>${escapeHtml(res.dashboard_sheet_name)}</strong>
                      <div class="muted-text" style="margin-top:4px;">
                        ${
                          ar
                            ? `${res.row_count ?? 0} صف • ${res.widgets_count ?? 0} ويدجت • جاهز للعرض أو التصدير كملف Excel مع رسوم أصلية!`
                            : `${res.row_count ?? 0} rows • ${res.widgets_count ?? 0} widgets • Ready to view or export as XLSX with native Excel charts!`
                        }
                      </div>
                    </div>
                  </div>
                `,
                footerButtons: [
                  { label: t("close"), variant: "btn-ghost", onClick: (c) => c() },
                  {
                    label: t("sdExportCreatedXlsx"),
                    variant: "btn-secondary",
                    onClick: (c) => {
                      c();
                      triggerSheetExport("xlsx", res.dashboard_sheet_name);
                    },
                  },
                  {
                    label: t("sdOpenCreatedSheet"),
                    variant: "btn-primary",
                    onClick: (c) => {
                      c();
                      openSheet(res.dashboard_sheet_name, "data");
                    },
                  },
                ],
              });
            } catch (err) {
              showToast(err.message, "error");
            }
          },
        },
      ],
    });
  }

  return {
    mount,
    refresh: () => activeMountedSheet && fetchAndRender(activeMountedSheet),
    rerenderCharts,
    resetSheet,
    resetAll,
  };
})();
