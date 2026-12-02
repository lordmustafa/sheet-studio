/* SheetStudio v2 — Cross-Sheet Statistics & Analytics View
 * Renders #crossAnalyticsView:
 *  - Workbook Health Score Gauge (0-100) + 6 breakdown bars + KPI summary cards
 *  - Switchable Overview Charts (Health Radar, Rows, Completeness, Primary Totals)
 *  - Bilingual Cross-Sheet Insights banner
 *  - Detected Relationships & Shared Keys cards with 1-click jump to Smart Lookup / Compare
 *  - Side-by-Side Sheets Comparison Table
 *  - Custom Cross-Sheet Metric Comparator with 6 switchable chart types + PNG download
 *  - Save Dashboard as Sheet (scope: "cross_sheet")
 */

window.CrossAnalyticsUI = (function () {
  const uiState = {
    lastData: null,
    includeDashboards: false,
    selectedSheets: [], // empty means all sheets
    metricRequests: [],
    metricChartType: "bar",
    overviewChartKey: "health_radar",
    activeOverviewChart: null,
    activeMetricChart: null,
    loadSeq: 0,
  };

  const HEALTH_BREAKDOWN_META = [
    { key: "completeness", max: 30, i18nKey: "crossHealthCompleteness", color: "#10b981" },
    { key: "type_consistency", max: 20, i18nKey: "crossHealthTypeConsistency", color: "#3b82f6" },
    { key: "uniqueness", max: 15, i18nKey: "crossHealthUniqueness", color: "#8b5cf6" },
    { key: "key_integrity", max: 15, i18nKey: "crossHealthKeyIntegrity", color: "#06b6d4" },
    { key: "header_quality", max: 10, i18nKey: "crossHealthHeaderQuality", color: "#f59e0b" },
    { key: "outlier_stability", max: 10, i18nKey: "crossHealthOutlierStability", color: "#ec4899" },
  ];

  const METRIC_CHART_TYPES = [
    { id: "bar", i18nKey: "chartBar" },
    { id: "hbar", i18nKey: "chartHBar" },
    { id: "donut", i18nKey: "chartDonut" },
    { id: "pie", i18nKey: "chartPie" },
    { id: "funnel", i18nKey: "chartFunnel" },
    { id: "radar", i18nKey: "chartRadar" },
  ];

  function reset() {
    uiState.lastData = null;
    uiState.includeDashboards = false;
    uiState.selectedSheets = [];
    uiState.metricRequests = [];
    uiState.metricChartType = "bar";
    uiState.overviewChartKey = "health_radar";
    uiState.activeOverviewChart = null;
    uiState.activeMetricChart = null;
    uiState.loadSeq += 1;
  }

  function healthTone(score) {
    if (score >= 80) return { color: "#10b981", cls: "good", ar: "ممتاز", en: "Excellent" };
    if (score >= 60) return { color: "#f59e0b", cls: "warn", ar: "جيد", en: "Good" };
    return { color: "#ef4444", cls: "bad", ar: "يحتاج مراجعة", en: "Needs Attention" };
  }

  function severityClass(sev) {
    const s = String(sev || "info").toLowerCase();
    if (s === "positive" || s === "ok" || s === "success") return "positive";
    if (s === "warning" || s === "warn") return "warning";
    if (s === "critical" || s === "error" || s === "danger") return "critical";
    return "info";
  }

  function seedMetricRequests(data) {
    if (uiState.metricRequests.length > 0) return;
    if (data && Array.isArray(data.metric_comparison) && data.metric_comparison.length) {
      uiState.metricRequests = data.metric_comparison.slice(0, 6).map((m) => ({
        sheet: m.sheet,
        column: m.column,
        agg: m.agg || "sum",
      }));
      return;
    }
    const sheets = (data && data.sheets_comparison) || [];
    const seeded = [];
    sheets.forEach((s) => {
      if (s.primary_metric_col && seeded.length < 5) {
        seeded.push({ sheet: s.name, column: s.primary_metric_col, agg: "sum" });
      }
    });
    uiState.metricRequests = seeded;
  }

  async function loadAndRender({ usePost = false, keepState = false } = {}) {
    const app = window.SheetStudioApp;
    const container = document.getElementById("crossAnalyticsView");
    if (!app || !container || !app.state.workbook || !app.state.workbook.loaded) return;

    const seq = ++uiState.loadSeq;
    const ar = app.state.lang === "ar";

    if (!keepState || !uiState.lastData) {
      container.innerHTML = `
        <div class="card" style="padding:36px;text-align:center;">
          <div class="spinner" style="margin:0 auto 12px;"></div>
          <div class="muted-text">${ar ? "جاري تحليل كل شيتات الملف والعلاقات بينها..." : "Analyzing all worksheets and cross-sheet relationships..."}</div>
        </div>
      `;
    }

    try {
      const shouldPost =
        usePost ||
        uiState.includeDashboards ||
        uiState.selectedSheets.length > 0 ||
        uiState.metricRequests.length > 0;

      let data;
      if (shouldPost) {
        data = await app.api("/api/workbook/cross-analytics", {
          method: "POST",
          body: {
            sheets: uiState.selectedSheets || [],
            metric_requests: uiState.metricRequests || [],
            include_dashboards: uiState.includeDashboards,
          },
        });
      } else {
        data = await app.api("/api/workbook/cross-analytics");
      }

      if (seq !== uiState.loadSeq) return;
      uiState.lastData = data;
      seedMetricRequests(data);
      renderView(container, data);
    } catch (err) {
      if (seq !== uiState.loadSeq) return;
      container.innerHTML = `<div class="card" style="padding:24px;color:var(--danger);">${app.escapeHtml(err.message)}</div>`;
      app.showToast(err.message, "error");
    }
  }

  function renderView(container, data) {
    const app = window.SheetStudioApp;
    const { state, t, escapeHtml, fmtNum, svgIcon, getSheetMeta, formatMetricDisplay } = app;
    const ar = state.lang === "ar";
    const summary = data.workbook_summary || {};
    const score = Math.max(0, Math.min(100, Math.round(Number(summary.health_score ?? 0))));
    const tone = healthTone(score);
    const radius = 46;
    const circ = 2 * Math.PI * radius;
    const dashOffset = circ * (1 - score / 100);
    const breakdown = summary.health_breakdown || {};
    const sheetsComp = data.sheets_comparison || [];
    const rels = data.relationships || [];
    const sharedCols = data.shared_columns || [];
    const insights = data.insights || [];
    const metricComp = data.metric_comparison || [];
    const allWorkbookSheets = (state.workbook && state.workbook.sheets) || [];

    const breakdownHtml = HEALTH_BREAKDOWN_META.map((item) => {
      const rawVal = Number(breakdown[item.key] ?? 0);
      const pct = rawVal > item.max ? Math.min(100, rawVal) : Math.min(100, Math.round((rawVal / item.max) * 100));
      const valLabel = rawVal > item.max ? `${Math.round(rawVal)}%` : `${Math.round(rawVal * 10) / 10} / ${item.max}`;
      return `
        <div class="ca-breakdown-row">
          <div class="ca-breakdown-top">
            <span>${escapeHtml(t(item.i18nKey))}</span>
            <span class="ca-breakdown-val">${escapeHtml(valLabel)}</span>
          </div>
          <div class="ca-breakdown-track">
            <div class="ca-breakdown-fill" style="width:${pct}%;background:${item.color};"></div>
          </div>
        </div>
      `;
    }).join("");

    const insightsHtml = insights.length
      ? `
        <div class="card ca-insights-card">
          <div class="card-header" style="margin-bottom:10px;">
            <h3>${svgIcon("spark", 17)} ${escapeHtml(t("crossInsightsTitle"))}</h3>
            <span class="count-pill">${insights.length}</span>
          </div>
          <div class="ca-insights-grid">
            ${insights
              .map((ins) => {
                const sc = severityClass(ins.severity);
                const title = ar ? ins.title_ar || ins.title_en : ins.title_en || ins.title_ar;
                const detail = ar ? ins.detail_ar || ins.detail_en : ins.detail_en || ins.detail_ar;
                return `
                  <div class="ca-insight-item ${sc}">
                    <div class="ca-insight-top">
                      <span class="ca-sev-dot ${sc}"></span>
                      <strong>${escapeHtml(title || "")}</strong>
                      ${ins.category ? `<span class="ca-cat-tag">${escapeHtml(ins.category)}</span>` : ""}
                    </div>
                    <p>${escapeHtml(detail || "")}</p>
                  </div>
                `;
              })
              .join("")}
          </div>
        </div>
      `
      : "";

    const relationshipsHtml = rels.length
      ? rels
          .map((rel, idx) => {
            const overlap = Math.min(100, Math.max(0, Number(rel.overlap_pct ?? 0)));
            const orphans = Number(rel.orphan_count ?? 0);
            const samples = (rel.orphan_samples || []).slice(0, 4);
            return `
              <div class="ca-rel-card">
                <div class="ca-rel-bridge">
                  <div class="ca-rel-endpoint">
                    <span class="ca-rel-sheet">${escapeHtml(rel.from_sheet)}</span>
                    <span class="ca-rel-col">${escapeHtml(rel.from_col)}</span>
                  </div>
                  <div class="ca-rel-mid">
                    <span class="ca-card-badge">${escapeHtml(rel.cardinality || "N:1")}</span>
                    <span class="ca-rel-arrow">${svgIcon("bridge", 15)}</span>
                  </div>
                  <div class="ca-rel-endpoint">
                    <span class="ca-rel-sheet">${escapeHtml(rel.to_sheet)}</span>
                    <span class="ca-rel-col">${escapeHtml(rel.to_col)}</span>
                  </div>
                </div>

                <div class="ca-rel-metrics">
                  <div class="progress-wrap" style="flex:1;">
                    <div class="progress-track"><div class="progress-fill" style="width:${overlap}%"></div></div>
                    <span style="font-weight:700;font-size:12px;">${overlap}%</span>
                  </div>
                  <span class="meta-pill">${ar ? "مطابقة:" : "Matched:"} ${rel.matched_keys ?? 0}</span>
                  ${rel.confidence != null ? `<span class="meta-pill">${ar ? "ثقة" : "Conf."} ${rel.confidence}%</span>` : ""}
                </div>

                ${
                  orphans > 0
                    ? `
                  <div class="ca-orphan-warn">
                    <span>⚠ ${escapeHtml(t("crossOrphansWarn", { count: orphans }))}</span>
                    ${
                      samples.length
                        ? `<div class="ca-orphan-chips">${samples.map((s) => `<span class="col-chip">${escapeHtml(String(s))}</span>`).join("")}</div>`
                        : ""
                    }
                  </div>
                `
                    : ""
                }

                <div class="ca-rel-actions">
                  <button type="button" class="btn btn-secondary btn-sm ca-jump-lookup" data-rel-idx="${idx}">
                    ${svgIcon("link", 14)}
                    <span>${escapeHtml(t("crossJumpLookup"))}</span>
                  </button>
                  <button type="button" class="btn btn-ghost btn-sm ca-jump-compare" data-rel-idx="${idx}">
                    ${svgIcon("compare", 14)}
                    <span>${escapeHtml(t("crossJumpReconcile"))}</span>
                  </button>
                </div>
              </div>
            `;
          })
          .join("")
      : `<div class="muted-text" style="padding:18px;text-align:center;">${escapeHtml(t("crossNoRelations"))}</div>`;

    const sharedColsHtml = sharedCols.length
      ? `
        <div class="ca-shared-cols-strip">
          <div class="ca-sub-heading">${escapeHtml(t("crossSharedColsTitle"))}</div>
          <div class="ca-shared-chips">
            ${sharedCols
              .slice(0, 14)
              .map(
                (sc) => `
                <div class="ca-shared-chip">
                  <strong>${escapeHtml(sc.normalized)}</strong>
                  <span class="muted-text">(${(sc.occurrences || []).map((o) => escapeHtml(o.sheet)).join(" · ")})</span>
                </div>`
              )
              .join("")}
          </div>
        </div>
      `
      : "";

    const compRowsHtml = sheetsComp
      .map((s) => {
        const sMeta = getSheetMeta(s.name);
        const pCol = s.primary_metric_col;
        const fmtVal = (v) => (v != null ? escapeHtml(pCol ? formatMetricDisplay(v, pCol, sMeta) : fmtNum(v)) : "—");
        return `
          <tr>
            <td>
              <button type="button" class="mini-link-btn ca-open-sheet-btn" data-sheet="${escapeHtml(s.name)}" style="font-size:13px;padding:2px 4px;">
                ${escapeHtml(s.name)} ↗
              </button>
            </td>
            <td class="num-cell">${(s.row_count ?? 0).toLocaleString()}</td>
            <td class="num-cell">${s.col_count ?? 0}</td>
            <td>
              <div class="progress-wrap">
                <div class="progress-track"><div class="progress-fill" style="width:${Math.min(100, s.completeness_pct ?? 0)}%"></div></div>
                <span>${s.completeness_pct ?? 0}%</span>
              </div>
            </td>
            <td class="num-cell">
              ${
                (s.duplicate_rows ?? 0) > 0
                  ? `<span class="status-badge warn">${s.duplicate_rows}</span>`
                  : `<span class="status-badge ok">0</span>`
              }
            </td>
            <td>${pCol ? `<span class="col-chip">${escapeHtml(pCol)}</span>` : "—"}</td>
            <td class="num-cell">${fmtVal(s.primary_metric_sum)}</td>
            <td class="num-cell">${fmtVal(s.primary_metric_avg)}</td>
            <td class="num-cell">${fmtVal(s.primary_metric_median)}</td>
            <td class="num-cell">${s.primary_metric_min != null ? `${fmtVal(s.primary_metric_min)} / ${fmtVal(s.primary_metric_max)}` : "—"}</td>
          </tr>
        `;
      })
      .join("");

    const sheetFilterPills = allWorkbookSheets
      .filter((s) => uiState.includeDashboards || !s.is_dashboard)
      .map((s) => {
        const checked = uiState.selectedSheets.length === 0 || uiState.selectedSheets.includes(s.name);
        return `
          <label class="check-pill ca-sheet-filter-pill">
            <input type="checkbox" class="ca-sheet-filter-chk" value="${escapeHtml(s.name)}" ${checked ? "checked" : ""} />
            <span>${escapeHtml(s.name)}</span>
          </label>
        `;
      })
      .join("");

    container.innerHTML = `
      <div class="page-header ca-page-header">
        <div>
          <h2 class="page-title">${escapeHtml(t("crossTitle"))}</h2>
          <p class="page-subtitle">${escapeHtml(t("crossSubtitle"))}</p>
        </div>
        <div class="page-header-actions">
          <label class="check-pill" style="height:36px;">
            <input type="checkbox" id="caIncludeDashboardsChk" ${uiState.includeDashboards ? "checked" : ""} />
            <span>${escapeHtml(t("crossIncludeDashboards"))}</span>
          </label>
          <button id="caRefreshBtn" type="button" class="btn btn-secondary btn-sm">
            ${svgIcon("zap", 15)}
            <span>${escapeHtml(t("crossRefresh"))}</span>
          </button>
          <button id="caSaveDashboardBtn" type="button" class="btn btn-primary btn-sm">
            ${svgIcon("layers", 15)}
            <span>${escapeHtml(t("sdSaveAsSheet"))}</span>
          </button>
        </div>
      </div>

      <!-- Health Score + KPIs + Overview Visual -->
      <div class="ca-hero-grid">
        <div class="card ca-health-card">
          <div class="card-header" style="margin-bottom:12px;">
            <h3>${escapeHtml(t("crossHealthScore"))}</h3>
            <span class="status-badge ${tone.cls === "good" ? "ok" : tone.cls === "warn" ? "warn" : "err"}">${escapeHtml(ar ? tone.ar : tone.en)}</span>
          </div>
          <div class="ca-health-body">
            <div class="ca-gauge-wrap">
              <svg class="ca-gauge-svg" viewBox="0 0 116 116" width="128" height="128">
                <circle class="ca-gauge-bg" cx="58" cy="58" r="${radius}" />
                <circle class="ca-gauge-fg" cx="58" cy="58" r="${radius}" stroke="${tone.color}" stroke-dasharray="${circ.toFixed(1)}" stroke-dashoffset="${dashOffset.toFixed(1)}" />
              </svg>
              <div class="ca-gauge-center">
                <span class="ca-gauge-num" style="color:${tone.color};">${score}</span>
                <span class="ca-gauge-sub">/ 100</span>
              </div>
            </div>
            <div class="ca-breakdown-list">
              ${breakdownHtml}
            </div>
          </div>
        </div>

        <div class="ca-right-stack">
          <div class="kpi-grid ca-kpi-grid">
            <div class="kpi-card">
              <span class="kpi-label">${escapeHtml(t("totalSheets"))}</span>
              <span class="kpi-value">${summary.analyzed_sheets ?? summary.sheet_count ?? 0}</span>
              <span class="kpi-sub">${ar ? `من أصل ${summary.sheet_count ?? 0} شيت` : `of ${summary.sheet_count ?? 0} sheets`}</span>
            </div>
            <div class="kpi-card">
              <span class="kpi-label">${escapeHtml(t("totalRows"))}</span>
              <span class="kpi-value">${(summary.total_rows ?? 0).toLocaleString()}</span>
              <span class="kpi-sub">${summary.total_columns ?? 0} ${escapeHtml(t("colsUnit"))} • ${(summary.total_cells ?? 0).toLocaleString()} ${ar ? "خلية" : "cells"}</span>
            </div>
            <div class="kpi-card">
              <span class="kpi-label">${escapeHtml(t("completeness"))}</span>
              <span class="kpi-value">${summary.avg_completeness_pct ?? 0}%</span>
              <span class="kpi-sub">${ar ? "متوسط اكتمال الخلايا" : "Average completeness"}</span>
            </div>
            <div class="kpi-card">
              <span class="kpi-label">${escapeHtml(t("crossDuplicates"))}</span>
              <span class="kpi-value">${(summary.duplicate_rows_total ?? 0).toLocaleString()}</span>
              <span class="kpi-sub">${rels.length} ${ar ? "علاقة مكتشفة" : "detected link(s)"}</span>
            </div>
          </div>

          <div class="card ca-overview-chart-card">
            <div class="card-header" style="flex-wrap:wrap;">
              <div class="segmented-control ca-chart-tabs" id="caOverviewChartSeg" style="width:auto;">
                <button type="button" class="segmented-btn ${uiState.overviewChartKey === "health_radar" ? "active" : ""}" data-val="health_radar">${ar ? "رادار الجودة" : "Health Radar"}</button>
                <button type="button" class="segmented-btn ${uiState.overviewChartKey === "rows_by_sheet" ? "active" : ""}" data-val="rows_by_sheet">${ar ? "السجلات" : "Rows"}</button>
                <button type="button" class="segmented-btn ${uiState.overviewChartKey === "completeness_by_sheet" ? "active" : ""}" data-val="completeness_by_sheet">${ar ? "الاكتمال %" : "Completeness"}</button>
                <button type="button" class="segmented-btn ${uiState.overviewChartKey === "primary_totals_by_sheet" ? "active" : ""}" data-val="primary_totals_by_sheet">${ar ? "إجمالي المقاييس" : "Primary Totals"}</button>
              </div>
              <button type="button" id="caDownloadOverviewPngBtn" class="btn btn-ghost btn-sm">
                ${svgIcon("download", 14)} PNG
              </button>
            </div>
            <div id="caOverviewChartBox" class="chart-box"></div>
          </div>
        </div>
      </div>

      ${insightsHtml}

      <!-- Detected Cross-Sheet Relationships & Shared Keys -->
      <div class="card">
        <div class="card-header">
          <h3>${svgIcon("link", 17)} ${escapeHtml(t("crossRelationshipsTitle"))}</h3>
          <span class="count-pill">${rels.length}</span>
        </div>
        <div class="ca-rel-grid">${relationshipsHtml}</div>
        ${sharedColsHtml}
      </div>

      <!-- Side-by-Side Sheets Comparison Table -->
      <div class="card">
        <div class="card-header" style="flex-wrap:wrap;">
          <h3>${escapeHtml(t("crossSheetsCompareTitle"))}</h3>
          <div class="ca-sheet-filter-bar">
            ${sheetFilterPills}
            <button type="button" id="caApplySheetsFilterBtn" class="btn btn-secondary btn-sm" style="height:30px;font-size:11.5px;">${escapeHtml(t("apply"))}</button>
          </div>
        </div>
        <div class="table-scroll">
          <table class="data-table">
            <thead>
              <tr>
                <th>${ar ? "الشيت" : "Sheet"}</th>
                <th>${escapeHtml(t("rowCountLabel"))}</th>
                <th>${escapeHtml(t("colsUnit"))}</th>
                <th>${escapeHtml(t("completeness"))}</th>
                <th>${escapeHtml(t("crossDuplicates"))}</th>
                <th>${escapeHtml(t("crossPrimaryMetric"))}</th>
                <th>${escapeHtml(t("sumLabel"))}</th>
                <th>${escapeHtml(t("avgLabel"))}</th>
                <th>${escapeHtml(t("medianLabel"))}</th>
                <th>${escapeHtml(t("minMaxLabel"))}</th>
              </tr>
            </thead>
            <tbody>${compRowsHtml || `<tr><td colspan="10" style="text-align:center;padding:24px;" class="muted-text">—</td></tr>`}</tbody>
          </table>
        </div>
      </div>

      <!-- Custom Cross-Sheet Metric Comparator -->
      <div class="card">
        <div class="card-header" style="flex-wrap:wrap;">
          <h3>${svgIcon("sigma", 17)} ${escapeHtml(t("crossMetricCompTitle"))}</h3>
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
            <select id="caMetricChartTypeSel" class="select-sm">
              ${METRIC_CHART_TYPES.map(
                (ct) => `<option value="${ct.id}" ${uiState.metricChartType === ct.id ? "selected" : ""}>${escapeHtml(t(ct.i18nKey))}</option>`
              ).join("")}
            </select>
            <button type="button" id="caDownloadMetricPngBtn" class="btn btn-secondary btn-sm">
              ${svgIcon("download", 14)} ${escapeHtml(t("downloadPng"))}
            </button>
          </div>
        </div>

        <div class="ca-comparator-layout">
          <div class="ca-comparator-builder">
            <div id="caMetricRowsList" class="ca-metric-rows"></div>
            <div class="ca-builder-actions">
              <button type="button" id="caAddMetricRowBtn" class="btn btn-secondary btn-sm">
                ${svgIcon("plus", 14)} ${escapeHtml(t("crossAddMetric"))}
              </button>
              <button type="button" id="caRunMetricCompareBtn" class="btn btn-primary btn-sm">
                ${svgIcon("zap", 14)} ${escapeHtml(t("crossRunCompare"))}
              </button>
            </div>
            ${
              metricComp.length
                ? `
              <div class="ca-metric-summary-list">
                ${metricComp
                  .map(
                    (m) => `
                    <div class="ca-metric-summary-item">
                      <span class="ca-metric-lbl">${escapeHtml(m.label)}</span>
                      <strong>${escapeHtml(formatMetricDisplay(m.value, m.column, getSheetMeta(m.sheet)))}</strong>
                    </div>`
                  )
                  .join("")}
              </div>
            `
                : ""
            }
          </div>

          <div class="ca-comparator-chart-wrap">
            <div id="caMetricChartBox" class="chart-box tall"></div>
          </div>
        </div>
      </div>
    `;

    bindViewEvents(container, data);
    renderOverviewMiniChart(data);
    renderMetricComparisonChart(data);
  }

  function renderMetricBuilderRows(container, data) {
    const app = window.SheetStudioApp;
    const { state, escapeHtml, svgIcon } = app;
    const ar = state.lang === "ar";
    const list = container.querySelector("#caMetricRowsList");
    if (!list) return;
    const wbSheets = (state.workbook && state.workbook.sheets) || [];
    const availableSheets = wbSheets.filter((s) => uiState.includeDashboards || !s.is_dashboard);
    if (!availableSheets.length) {
      list.innerHTML = `<div class="muted-text">—</div>`;
      return;
    }

    if (!uiState.metricRequests.length) {
      const first = availableSheets[0];
      const firstCol = (first.numeric_columns && first.numeric_columns[0]) || (first.columns && first.columns[0]) || "";
      if (firstCol) uiState.metricRequests.push({ sheet: first.name, column: firstCol, agg: "sum" });
    }

    list.innerHTML = "";
    uiState.metricRequests.forEach((req, idx) => {
      const row = document.createElement("div");
      row.className = "ca-metric-row";
      const sheetMeta = availableSheets.find((s) => s.name === req.sheet) || availableSheets[0];
      req.sheet = sheetMeta.name;
      const numCols = sheetMeta.numeric_columns && sheetMeta.numeric_columns.length ? sheetMeta.numeric_columns : sheetMeta.columns || [];
      if (!numCols.includes(req.column) && numCols.length) req.column = numCols[0];

      row.innerHTML = `
        <select class="input ca-mr-sheet">
          ${availableSheets.map((s) => `<option value="${escapeHtml(s.name)}" ${s.name === req.sheet ? "selected" : ""}>${escapeHtml(s.name)}</option>`).join("")}
        </select>
        <select class="input ca-mr-col">
          ${numCols.map((c) => `<option value="${escapeHtml(c)}" ${c === req.column ? "selected" : ""}>${escapeHtml(c)}</option>`).join("")}
        </select>
        <select class="input ca-mr-agg">
          <option value="sum" ${req.agg === "sum" ? "selected" : ""}>SUM</option>
          <option value="avg" ${req.agg === "avg" ? "selected" : ""}>AVG</option>
          <option value="max" ${req.agg === "max" ? "selected" : ""}>MAX</option>
          <option value="min" ${req.agg === "min" ? "selected" : ""}>MIN</option>
          <option value="count" ${req.agg === "count" ? "selected" : ""}>COUNT</option>
        </select>
        <button type="button" class="icon-btn danger ca-mr-del" title="${ar ? "حذف" : "Remove"}" style="height:38px;width:38px;">
          ${svgIcon("trash", 14)}
        </button>
      `;

      const sSel = row.querySelector(".ca-mr-sheet");
      const cSel = row.querySelector(".ca-mr-col");
      const aSel = row.querySelector(".ca-mr-agg");

      sSel.addEventListener("change", () => {
        req.sheet = sSel.value;
        const sm = availableSheets.find((s) => s.name === req.sheet) || availableSheets[0];
        const cols = sm.numeric_columns && sm.numeric_columns.length ? sm.numeric_columns : sm.columns || [];
        req.column = cols[0] || "";
        cSel.innerHTML = cols.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
      });
      cSel.addEventListener("change", () => {
        req.column = cSel.value;
      });
      aSel.addEventListener("change", () => {
        req.agg = aSel.value;
      });
      row.querySelector(".ca-mr-del").addEventListener("click", () => {
        if (uiState.metricRequests.length <= 1) return;
        uiState.metricRequests.splice(idx, 1);
        renderMetricBuilderRows(container, data);
      });

      list.appendChild(row);
    });
  }

  function bindViewEvents(container, data) {
    const app = window.SheetStudioApp;
    const rels = data.relationships || [];

    const incChk = container.querySelector("#caIncludeDashboardsChk");
    if (incChk) {
      incChk.addEventListener("change", () => {
        uiState.includeDashboards = Boolean(incChk.checked);
        uiState.selectedSheets = [];
        loadAndRender({ usePost: true, keepState: true });
      });
    }

    const refreshBtn = container.querySelector("#caRefreshBtn");
    if (refreshBtn) {
      refreshBtn.addEventListener("click", () => loadAndRender({ usePost: uiState.metricRequests.length > 0, keepState: true }));
    }

    const saveBtn = container.querySelector("#caSaveDashboardBtn");
    if (saveBtn) {
      saveBtn.addEventListener("click", openSaveCrossDashboardModal);
    }

    // Overview mini-chart tabs
    const seg = container.querySelector("#caOverviewChartSeg");
    if (seg) {
      seg.querySelectorAll(".segmented-btn").forEach((btn) => {
        btn.addEventListener("click", () => {
          uiState.overviewChartKey = btn.dataset.val;
          seg.querySelectorAll(".segmented-btn").forEach((b) => b.classList.toggle("active", b === btn));
          renderOverviewMiniChart(data);
        });
      });
    }

    const dlOvBtn = container.querySelector("#caDownloadOverviewPngBtn");
    if (dlOvBtn) {
      dlOvBtn.addEventListener("click", () => {
        if (uiState.activeOverviewChart) {
          uiState.activeOverviewChart.downloadPng(`workbook_${uiState.overviewChartKey}.png`);
        }
      });
    }

    // Relationship jump buttons
    container.querySelectorAll(".ca-jump-lookup").forEach((btn) => {
      btn.addEventListener("click", () => {
        const rel = rels[Number(btn.dataset.relIdx)];
        if (!rel) return;
        app.openSheet(rel.from_sheet, "smart", {
          smartTool: "lookup",
          smartPrefill: {
            tool: "lookup",
            source_key: rel.from_col,
            target_sheet: rel.to_sheet,
            target_key: rel.to_col,
          },
        });
      });
    });

    container.querySelectorAll(".ca-jump-compare").forEach((btn) => {
      btn.addEventListener("click", () => {
        const rel = rels[Number(btn.dataset.relIdx)];
        if (!rel) return;
        app.openSheet(rel.from_sheet, "smart", {
          smartTool: "compare",
          smartPrefill: {
            tool: "compare",
            key_a: rel.from_col,
            sheet_b: rel.to_sheet,
            key_b: rel.to_col,
          },
        });
      });
    });

    // Click sheet name in comparison table
    container.querySelectorAll(".ca-open-sheet-btn").forEach((btn) => {
      btn.addEventListener("click", () => app.openSheet(btn.dataset.sheet, "data"));
    });

    // Apply selected sheets filter
    const applySheetsBtn = container.querySelector("#caApplySheetsFilterBtn");
    if (applySheetsBtn) {
      applySheetsBtn.addEventListener("click", () => {
        const allChks = Array.from(container.querySelectorAll(".ca-sheet-filter-chk"));
        const checked = allChks.filter((c) => c.checked).map((c) => c.value);
        if (!checked.length) {
          app.showToast(app.state.lang === "ar" ? "اختر شيتاً واحداً على الأقل" : "Select at least one sheet", "warn");
          return;
        }
        uiState.selectedSheets = checked.length === allChks.length ? [] : checked;
        loadAndRender({ usePost: true, keepState: true });
      });
    }

    // Metric Comparator Builder
    renderMetricBuilderRows(container, data);

    const addMetricBtn = container.querySelector("#caAddMetricRowBtn");
    if (addMetricBtn) {
      addMetricBtn.addEventListener("click", () => {
        const wbSheets = ((app.state.workbook && app.state.workbook.sheets) || []).filter(
          (s) => uiState.includeDashboards || !s.is_dashboard
        );
        if (!wbSheets.length) return;
        const pick = wbSheets[uiState.metricRequests.length % wbSheets.length];
        const col = (pick.numeric_columns && pick.numeric_columns[0]) || (pick.columns && pick.columns[0]) || "";
        uiState.metricRequests.push({ sheet: pick.name, column: col, agg: "sum" });
        renderMetricBuilderRows(container, data);
      });
    }

    const runCompareBtn = container.querySelector("#caRunMetricCompareBtn");
    if (runCompareBtn) {
      runCompareBtn.addEventListener("click", () => loadAndRender({ usePost: true, keepState: true }));
    }

    const chartTypeSel = container.querySelector("#caMetricChartTypeSel");
    if (chartTypeSel) {
      chartTypeSel.addEventListener("change", () => {
        uiState.metricChartType = chartTypeSel.value;
        renderMetricComparisonChart(data);
      });
    }

    const dlMetricBtn = container.querySelector("#caDownloadMetricPngBtn");
    if (dlMetricBtn) {
      dlMetricBtn.addEventListener("click", () => {
        if (uiState.activeMetricChart) {
          uiState.activeMetricChart.downloadPng(`cross_sheet_metrics_${uiState.metricChartType}.png`);
        }
      });
    }
  }

  function renderOverviewMiniChart(data) {
    const app = window.SheetStudioApp;
    const box = document.getElementById("caOverviewChartBox");
    if (!box || !data || !window.ExcelCharts) return;
    const ar = app.state.lang === "ar";
    const charts = data.charts || {};
    const key = uiState.overviewChartKey;

    if (key === "health_radar") {
      const raw = charts.health_radar || [];
      const items = raw.map((it) => ({
        label: ar ? it.label_ar || it.label : it.label_en || it.label,
        value: Number(it.value ?? 0),
      }));
      uiState.activeOverviewChart = window.ExcelCharts.render(box, {
        type: "radar",
        items,
      });
    } else if (key === "completeness_by_sheet") {
      uiState.activeOverviewChart = window.ExcelCharts.render(box, {
        type: "hbar",
        items: charts.completeness_by_sheet || [],
        formatValue: (v) => `${Math.round(Number(v) * 10) / 10}%`,
      });
    } else if (key === "primary_totals_by_sheet") {
      uiState.activeOverviewChart = window.ExcelCharts.render(box, {
        type: "bar",
        items: charts.primary_totals_by_sheet || [],
      });
    } else {
      uiState.activeOverviewChart = window.ExcelCharts.render(box, {
        type: "bar",
        items: charts.rows_by_sheet || [],
      });
    }
  }

  function renderMetricComparisonChart(data) {
    const box = document.getElementById("caMetricChartBox");
    if (!box || !data || !window.ExcelCharts) return;
    const items = (data.metric_comparison || []).map((m) => ({
      label: m.label || `${m.sheet} · ${m.column}`,
      value: Number(m.value ?? 0),
      count: m.row_count,
    }));
    uiState.activeMetricChart = window.ExcelCharts.render(box, {
      type: uiState.metricChartType,
      items,
    });
  }

  function rerenderCharts() {
    if (!uiState.lastData) return;
    renderOverviewMiniChart(uiState.lastData);
    renderMetricComparisonChart(uiState.lastData);
  }

  function openSaveCrossDashboardModal() {
    const app = window.SheetStudioApp;
    if (!app) return;
    const { state, t, api, escapeHtml, showToast, openModal, refreshAfterWorkbookMutation, openSheet } = app;
    const ar = state.lang === "ar";
    const defaultName = ar ? "لوحة_تحليل_الملف" : "Workbook_Dashboard";
    const defaultTitle = ar ? "لوحة الإحصائيات الشاملة بين الشيتات" : "Cross-Sheet Executive Dashboard";

    openModal({
      title: t("sdSaveModalTitle"),
      bodyHtml: `
        <div class="form-group">
          <label for="caDashNameInp">${escapeHtml(t("sdSaveSheetName"))}</label>
          <input id="caDashNameInp" class="input" maxlength="31" value="${escapeHtml(defaultName)}" />
        </div>
        <div class="form-group">
          <label for="caDashTitleInp">${escapeHtml(t("sdSaveReportTitle"))}</label>
          <input id="caDashTitleInp" class="input" value="${escapeHtml(defaultTitle)}" />
        </div>
        <label class="toggle-row">
          <span class="toggle-row-text">
            <span class="toggle-row-title">${escapeHtml(t("sdReplaceExisting"))}</span>
          </span>
          <span class="toggle-switch">
            <input type="checkbox" id="caDashReplaceChk" />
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
            const dashboard_sheet_name = (document.getElementById("caDashNameInp").value || "").trim() || defaultName;
            const title = (document.getElementById("caDashTitleInp").value || "").trim() || defaultTitle;
            const replace_existing = Boolean(document.getElementById("caDashReplaceChk").checked);
            try {
              const res = await api("/api/dashboards/save-as-sheet", {
                method: "POST",
                body: {
                  scope: "cross_sheet",
                  sheet_name: null,
                  dashboard_sheet_name,
                  title,
                  lang: state.lang,
                  replace_existing,
                  metric_requests: uiState.metricRequests,
                  sheets: uiState.selectedSheets,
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
              openSheet(res.dashboard_sheet_name, "data");
            } catch (err) {
              showToast(err.message, "error");
            }
          },
        },
      ],
    });
  }

  return {
    loadAndRender,
    rerenderCharts,
    reset,
  };
})();
