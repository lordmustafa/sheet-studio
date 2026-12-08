/* SheetStudio Frontend SPA Controller */

(function () {
  const SHEET_COLORS = [
    "#10b981", "#3b82f6", "#8b5cf6", "#f59e0b", "#ec4899",
    "#06b6d4", "#f97316", "#6366f1", "#14b8a6", "#ef4444",
  ];

  const INIT_PARAMS = new URLSearchParams(window.location.search);
  const IS_EXCEL_DIALOG = INIT_PARAMS.get("excelDialog") === "1";

  const state = {
    lang: (INIT_PARAMS.get("lang") || localStorage.getItem("ep_lang") || "ar").toLowerCase() === "en" ? "en" : "ar",
    theme: ["light", "dark"].includes((INIT_PARAMS.get("theme") || "").toLowerCase())
      ? INIT_PARAMS.get("theme").toLowerCase()
      : localStorage.getItem("ep_theme") || "dark",
    browserOnlyMode: false,
    workbook: null,
    view: "welcome", // welcome | overview | cross_analytics | sheet
    activeSheet: null,
    activeTab: "data", // data | dashboard | smart | analytics | pivot | charts
    lastInsightsTab: "dashboard",
    activeSmartTool: "lookup", // lookup | compare | rollup | append | filter | splitSheet | rules | transform | recipes
    pendingSmartPrefill: null,
    sheetState: {}, // per-sheet { search, filters, sortBy, sortDir, page, pageSize, hiddenCols, selectedIds }
    lastQueryResult: null,
    lastPivotResult: null,
    activeStudioChart: null,
    graphStatus: null,
    graphPollTimer: null,
  };

  // Race-condition sequence guards so rapid sheet switches never render stale data
  const requestSeq = {
    table: 0,
    analytics: 0,
    pivot: 0,
    chart: 0,
  };

  function bumpSheetRequestSeq() {
    requestSeq.table += 1;
    requestSeq.analytics += 1;
    requestSeq.pivot += 1;
    requestSeq.chart += 1;
  }

  function getSheetMonogram(name) {
    let s = String(name || "").trim();
    if (!s) return "S";
    if (s.startsWith("ال") && s.length > 2) {
      s = s.slice(2).trim();
    }
    s = s.replace(/^[\s_\-–—.]+/, "");
    return (s.charAt(0) || String(name).trim().charAt(0) || "S").toUpperCase();
  }

  function fmtNum(n) {
    if (window.ExcelCharts && typeof window.ExcelCharts.fmtNum === "function") {
      return window.ExcelCharts.fmtNum(n);
    }
    if (n === null || n === undefined || Number.isNaN(Number(n))) return "0";
    return Number(n).toLocaleString("en-US", { maximumFractionDigits: 2 });
  }

  function isNumericType(ctype) {
    return ctype === "number" || ctype === "integer" || ctype === "currency" || ctype === "percentage";
  }

  function getEffectiveColumnType(meta, col) {
    if (!meta) return "text";
    const fmt = (meta.column_formats || {})[col];
    if (fmt && fmt.type) return fmt.type;
    return (meta.column_types || {})[col] || "text";
  }

  function formatCellDisplay(value, col, meta = null) {
    if (value === null || value === undefined) return "";
    if (typeof value === "string" && value.trim() === "") return "";
    const resolvedMeta = meta || getSheetMeta(state.activeSheet);
    const fmtSpec = resolvedMeta && resolvedMeta.column_formats ? resolvedMeta.column_formats[col] : null;
    const ctype = getEffectiveColumnType(resolvedMeta, col);

    if (fmtSpec && window.SheetFormat && typeof window.SheetFormat.formatCellValue === "function") {
      try {
        const formatted = window.SheetFormat.formatCellValue(value, fmtSpec, state.lang);
        if (formatted !== undefined && formatted !== null) return String(formatted);
      } catch {
        // fallback below
      }
    }

    if (isNumericType(ctype)) {
      const s = String(value).trim();
      if (s === "") return "";
      const n = Number(s);
      if (!Number.isNaN(n)) {
        if (window.SheetFormat && typeof window.SheetFormat.formatCellValue === "function") {
          try {
            return String(window.SheetFormat.formatCellValue(n, { type: ctype, thousands: true }, state.lang));
          } catch {
            // fallback
          }
        }
        return n.toLocaleString("en-US", { maximumFractionDigits: 4 });
      }
    }
    return String(value);
  }

  function formatMetricDisplay(numVal, col, meta = null) {
    if (numVal === null || numVal === undefined || Number.isNaN(Number(numVal))) return "—";
    const resolvedMeta = meta || getSheetMeta(state.activeSheet);
    const fmtSpec = resolvedMeta && resolvedMeta.column_formats ? resolvedMeta.column_formats[col] : null;
    if (fmtSpec && isNumericType(fmtSpec.type) && window.SheetFormat && typeof window.SheetFormat.formatCellValue === "function") {
      try {
        return String(window.SheetFormat.formatCellValue(Number(numVal), fmtSpec, state.lang));
      } catch {
        // fallback
      }
    }
    return fmtNum(numVal);
  }

  function triggerSheetExport(fmt, sheetName = null) {
    if (fmt === "print") {
      window.print();
      return;
    }
    if (state.browserOnlyMode && window.BrowserWorkbookEngine) {
      window.BrowserWorkbookEngine.triggerExport(fmt, sheetName);
    } else if (sheetName) {
      window.location.href = `/api/export/sheet/${encodeURIComponent(fmt)}/${encodeURIComponent(sheetName)}`;
    } else {
      window.location.href = "/api/export/workbook";
    }
  }

  // Unified crisp Lucide-style SVG icon set (replaces raw emojis everywhere)
  const SVG_PATHS = {
    link: '<path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/>',
    compare: '<path d="M16 3h5v5"/><path d="M8 21H3v-5"/><path d="M21 3l-7 7"/><path d="M3 21l7-7"/>',
    sigma: '<path d="M18 7V4H6l6 8-6 8h12v-3"/>',
    layers: '<polygon points="12 2 2 7 12 12 22 7 12 2"/><polyline points="2 17 12 22 22 17"/><polyline points="2 12 12 17 22 12"/>',
    filter: '<polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3"/>',
    splitSheet: '<rect x="3" y="3" width="7" height="7" rx="1.5"/><rect x="14" y="3" width="7" height="7" rx="1.5"/><rect x="3" y="14" width="7" height="7" rx="1.5"/><rect x="14" y="14" width="7" height="7" rx="1.5"/>',
    rules: '<path d="M6 3v12"/><circle cx="18" cy="6" r="3"/><circle cx="6" cy="18" r="3"/><path d="M18 9a9 9 0 0 1-9 9"/>',
    columns: '<rect x="3" y="3" width="18" height="18" rx="2"/><line x1="12" y1="3" x2="12" y2="21"/><path d="M8 9l-2 3 2 3"/><path d="M16 9l2 3-2 3"/>',
    zap: '<polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>',
    download: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>',
    plus: '<path d="M12 5v14M5 12h14"/>',
    trash: '<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6M14 11v6"/>',
    bridge: '<path d="M7 16l-4-4 4-4"/><path d="M17 8l4 4-4 4"/><line x1="3" y1="12" x2="21" y2="12"/>',
    eye: '<path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/>',
    check: '<polyline points="20 6 9 17 4 12"/>',
    spark: '<path d="M12 3l1.9 5.8L20 11l-6.1 2.2L12 19l-1.9-5.8L4 11l6.1-2.2z"/>',
    file: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="16" y2="17"/>',
    wallet: '<rect x="2" y="5" width="20" height="14" rx="2"/><path d="M16 12h4"/>',
    trendingUp: '<polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/>',
    box: '<path d="M21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16z"/><polyline points="3.27 6.96 12 12.01 20.73 6.96"/><line x1="12" y1="22.08" x2="12" y2="12"/>',
    users: '<path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>',
    briefcase: '<rect x="2" y="7" width="20" height="14" rx="2"/><path d="M16 21V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16"/>',
    heartPulse: '<path d="M22 12h-4l-3 9L9 3l-3 9H2"/>',
    building: '<path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/>',
    graduationCap: '<path d="M22 10v6M2 10l10-5 10 5-10 5z"/><path d="M6 12v5c3 3 9 3 12 0v-5"/>',
  };

  const TEMPLATE_ICON_MAP = {
    personal_budget: "wallet",
    sales_crm: "trendingUp",
    inventory_store: "box",
    hr_payroll: "users",
    projects_freelance: "briefcase",
    clinic_bookings: "heartPulse",
    real_estate_rentals: "building",
    education_courses: "graduationCap",
  };

  function svgIcon(name, size = 16) {
    const inner = SVG_PATHS[name] || SVG_PATHS.file;
    return `<svg width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">${inner}</svg>`;
  }

  const $ = (id) => document.getElementById(id);

  function t(key, vars = {}) {
    const dict = (window.I18N && window.I18N[state.lang]) || window.I18N.ar;
    let text = dict[key] || key;
    for (const [k, v] of Object.entries(vars)) {
      text = text.replace(`{${k}}`, String(v));
    }
    return text;
  }

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function showToast(message, type = "success", duration = 4200) {
    const el = document.createElement("div");
    el.className = `toast ${type}`;
    el.textContent = message;
    $("toastContainer").appendChild(el);
    setTimeout(() => {
      el.style.opacity = "0";
      el.style.transition = "opacity 0.25s ease";
      setTimeout(() => el.remove(), 260);
    }, duration);
  }

  function setLoading(show, text = "") {
    $("loadingOverlay").classList.toggle("hidden", !show);
    if (text) $("loadingText").textContent = text;
    else $("loadingText").textContent = t("loadingWorkbook");
  }

  async function probeBackend() {
    const host = (window.location.hostname || "").toLowerCase();
    // Skip network probe completely on static cloud deployments or file:// so zero 404 console errors occur!
    if (
      host.endsWith(".github.io") ||
      host.endsWith(".pages.dev") ||
      host.endsWith(".m0stafa.dev") ||
      host.endsWith(".workers.dev") ||
      window.location.protocol === "file:"
    ) {
      state.browserOnlyMode = true;
      $("msAccountBtn").classList.add("hidden");
      return;
    }
    try {
      const ctrl = new AbortController();
      const timer = setTimeout(() => ctrl.abort(), 1400);
      const resp = await fetch("/api/health", { signal: ctrl.signal });
      clearTimeout(timer);
      if (resp.ok) {
        const j = await resp.json();
        state.browserOnlyMode = j.status !== "ok";
      } else {
        state.browserOnlyMode = true;
      }
    } catch {
      state.browserOnlyMode = true;
    }
    if (state.browserOnlyMode) {
      $("msAccountBtn").classList.add("hidden");
    }
  }

  async function api(path, options = {}) {
    if (state.browserOnlyMode && window.BrowserWorkbookEngine) {
      return window.BrowserWorkbookEngine.handleApi(path, options);
    }
    const opts = {
      headers: { ...(options.headers || {}) },
      ...options,
    };
    if (opts.body && !(opts.body instanceof FormData) && typeof opts.body !== "string") {
      opts.headers["Content-Type"] = "application/json";
      opts.body = JSON.stringify(opts.body);
    }
    const resp = await fetch(path, opts);
    if (!resp.ok) {
      let detail = `HTTP ${resp.status}`;
      try {
        const json = await resp.json();
        if (json && json.detail) {
          if (typeof json.detail === "object") {
            detail = (state.lang === "ar" ? json.detail.hint_ar : json.detail.hint_en) || json.detail.message || detail;
          } else {
            detail = json.detail;
          }
        }
      } catch {
        // ignore parse error
      }
      throw new Error(detail);
    }
    const ct = resp.headers.get("content-type") || "";
    if (ct.includes("application/json")) return resp.json();
    return resp;
  }

  // --- Theme & Language ---

  function applyTheme() {
    document.documentElement.setAttribute("data-theme", state.theme);
    localStorage.setItem("ep_theme", state.theme);
    $("themeIconSun").classList.toggle("hidden", state.theme !== "dark");
    $("themeIconMoon").classList.toggle("hidden", state.theme === "dark");
    // Re-render visible chart if any
    if (state.view === "overview" && state.workbook) renderOverviewChart();
    if (state.view === "cross_analytics" && window.CrossAnalyticsUI) window.CrossAnalyticsUI.rerenderCharts();
    if (state.view === "sheet" && state.activeTab === "dashboard" && window.SmartDashboardUI) window.SmartDashboardUI.rerenderCharts();
    if (state.view === "sheet" && state.activeTab === "charts") renderStudioChart();
    if (state.view === "sheet" && state.activeTab === "pivot" && state.lastPivotResult) renderPivotChart(state.lastPivotResult);
  }

  function applyLanguage() {
    document.documentElement.lang = state.lang;
    document.documentElement.dir = state.lang === "ar" ? "rtl" : "ltr";
    localStorage.setItem("ep_lang", state.lang);
    $("langToggleBtn").textContent = state.lang === "ar" ? "EN" : "ع";
    if ($("quickGuideBtn")) $("quickGuideBtn").title = state.lang === "ar" ? "كيف أستخدمه؟ — دليل سريع" : "How to Use — Quick Guide";
    if ($("heroAddinLabel")) $("heroAddinLabel").textContent = state.lang === "ar" ? "تشغيل كإضافة داخل برنامج Excel نفسه" : "Use as Native Add-in Inside Microsoft Excel";
    if ($("dropzoneTitle")) $("dropzoneTitle").textContent = state.lang === "ar" ? "أفلت ملف الإكسل هنا لقراءة كل الشيتات فوراً!" : "Drop your Excel file here to read all sheets!";
    if ($("dropzoneSub")) $("dropzoneSub").textContent = state.lang === "ar" ? "يدعم .xlsx و .xlsm و .xls و .csv بدون أي إعدادات" : "Supports .xlsx, .xlsm, .xls, and .csv with zero setup";

    document.querySelectorAll("[data-i18n]").forEach((el) => {
      // Preserve dynamic Pivot / Chart titles when a sheet is active
      if (state.view === "sheet" && (el.id === "studioChartTitle" || el.id === "pivotResultTitle")) return;
      el.textContent = t(el.dataset.i18n);
    });
    document.querySelectorAll("[data-i18n-placeholder]").forEach((el) => {
      el.placeholder = t(el.dataset.i18nPlaceholder);
    });
    document.querySelectorAll("[data-i18n-title]").forEach((el) => {
      el.title = t(el.dataset.i18nTitle);
    });

    renderTemplatesGallery();

    if (state.workbook && state.workbook.loaded) {
      renderSidebar();
      if (state.view === "overview") renderOverview();
      if (state.view === "cross_analytics" && window.CrossAnalyticsUI) {
        window.CrossAnalyticsUI.loadAndRender({ keepState: true });
      }
      if (state.view === "sheet" && state.activeSheet) {
        const meta = getSheetMeta(state.activeSheet);
        if (meta) {
          $("sheetStatsBadge").textContent = `${meta.row_count} ${t("rowsUnit")} × ${meta.col_count} ${t("colsUnit")}`;
        }
        if (state.activeTab === "data") fetchAndRenderSheetTable();
        else if (state.activeTab === "dashboard" && window.SmartDashboardUI) window.SmartDashboardUI.mount(state.activeSheet);
        else if (state.activeTab === "smart") renderSmartToolsTab();
        else if (state.activeTab === "analytics") loadAndRenderAnalytics();
        else if (state.activeTab === "pivot") runPivot();
        else if (state.activeTab === "charts") {
          syncChartStudioControlsVisibility();
          renderStudioChart();
        }
      }
    }
  }

  // --- Per-Sheet UI State ---

  function getSheetState(sheetName) {
    if (!state.sheetState[sheetName]) {
      state.sheetState[sheetName] = {
        search: "",
        filters: [],
        filterLogic: "and",
        sortBy: null,
        sortDir: "asc",
        page: 1,
        pageSize: 50,
        hiddenCols: new Set(),
        selectedIds: new Set(),
      };
    }
    return state.sheetState[sheetName];
  }

  function getSheetMeta(sheetName) {
    if (!state.workbook || !state.workbook.sheets) return null;
    return state.workbook.sheets.find((s) => s.name === sheetName) || null;
  }

  // --- Modal Helper ---

  function openModal({ title, bodyHtml, footerButtons = [], onMount = null, wide = false }) {
    $("modalDialog").classList.toggle("modal-wide", Boolean(wide));
    $("modalTitle").textContent = title;
    $("modalBody").innerHTML = bodyHtml;
    const footer = $("modalFooter");
    footer.innerHTML = "";
    footerButtons.forEach((btn) => {
      const b = document.createElement("button");
      b.className = `btn ${btn.variant || "btn-ghost"} btn-sm`;
      b.textContent = btn.label;
      b.type = "button";
      b.addEventListener("click", () => btn.onClick && btn.onClick(closeModal));
      footer.appendChild(b);
    });
    $("modalBackdrop").classList.remove("hidden");
    if (onMount) onMount($("modalBody"), closeModal);
  }

  function closeModal() {
    if (state.graphPollTimer) {
      clearInterval(state.graphPollTimer);
      state.graphPollTimer = null;
    }
    $("modalBackdrop").classList.add("hidden");
    $("modalDialog").classList.remove("modal-wide");
    $("modalBody").innerHTML = "";
    $("modalFooter").innerHTML = "";
  }

  function openConfirmModal({ title, message, confirmLabel, onConfirm }) {
    openModal({
      title: title || t("confirmDelete"),
      bodyHtml: `<p style="font-size:14px;line-height:1.6;">${escapeHtml(message)}</p>`,
      footerButtons: [
        { label: t("cancel"), variant: "btn-ghost", onClick: (c) => c() },
        {
          label: confirmLabel || t("confirmBtn"),
          variant: "btn-danger",
          onClick: async (close) => {
            close();
            await onConfirm();
          },
        },
      ],
    });
  }

  function openPromptModal({ title, label, initialValue = "", onSubmit }) {
    openModal({
      title,
      bodyHtml: `
        <div class="form-group">
          <label for="promptModalInput">${escapeHtml(label)}</label>
          <input id="promptModalInput" class="input" value="${escapeHtml(initialValue)}" />
        </div>
      `,
      onMount: (body, close) => {
        const inp = body.querySelector("#promptModalInput");
        inp.focus();
        inp.select();
        inp.addEventListener("keydown", async (e) => {
          if (e.key === "Enter") {
            e.preventDefault();
            const val = inp.value.trim();
            if (!val) return;
            close();
            await onSubmit(val);
          }
        });
      },
      footerButtons: [
        { label: t("cancel"), variant: "btn-ghost", onClick: (c) => c() },
        {
          label: t("save"),
          variant: "btn-primary",
          onClick: async (close) => {
            const val = ($("promptModalInput") || {}).value?.trim();
            if (!val) return;
            close();
            await onSubmit(val);
          },
        },
      ],
    });
  }

  function syncSidebarBackdrop() {
    const sb = $("sidebar");
    const bd = $("sidebarBackdrop");
    if (!sb || !bd) return;
    const isDrawer = window.innerWidth <= 900;
    const isOpen = !sb.classList.contains("collapsed");
    bd.classList.toggle("hidden", !(isDrawer && isOpen));
  }

  // --- Sidebar & Navigation ---

  function renderWorkbookBars() {
    const wb = state.workbook;
    const hasWb = Boolean(wb && wb.loaded);
    const inWorkspace = hasWb && state.view !== "welcome";

    if ($("topbarWelcomeContext")) $("topbarWelcomeContext").classList.toggle("hidden", inWorkspace);
    if ($("topbarWorkbookContext")) $("topbarWorkbookContext").classList.toggle("hidden", !inWorkspace);
    if ($("topbarExportWbBtn")) $("topbarExportWbBtn").classList.toggle("hidden", !inWorkspace);
    if ($("workbookSheetsBar")) $("workbookSheetsBar").classList.toggle("hidden", !inWorkspace);

    if (!hasWb) return;

    if ($("topbarWbName")) {
      $("topbarWbName").textContent = wb.filename || "workbook.xlsx";
      $("topbarWbName").title = wb.filename || "";
    }
    if ($("topbarDirtyDot")) $("topbarDirtyDot").classList.toggle("hidden", !wb.dirty);

    if ($("bottomOverviewTab")) $("bottomOverviewTab").classList.toggle("active", state.view === "overview");
    if ($("bottomCrossAnalyticsTab")) $("bottomCrossAnalyticsTab").classList.toggle("active", state.view === "cross_analytics");

    const bottomList = $("bottomSheetTabsList");
    if (bottomList) {
      bottomList.innerHTML = "";
      let activeBtn = null;
      wb.sheets.forEach((s, idx) => {
        const color = SHEET_COLORS[idx % SHEET_COLORS.length];
        const isActive = state.view === "sheet" && state.activeSheet === s.name;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = `wb-sheet-tab ${isActive ? "active" : ""}`;
        btn.title = `${s.name} (${s.row_count})`;
        btn.innerHTML = `
          <span class="sheet-dot" style="background:${color}"></span>
          <span>${escapeHtml(s.name)}</span>
          <span class="wb-tab-count">${s.row_count}</span>
        `;
        btn.addEventListener("click", () => openSheetPage(s.name));
        bottomList.appendChild(btn);
        if (isActive) activeBtn = btn;
      });
      if (activeBtn && typeof activeBtn.scrollIntoView === "function") {
        requestAnimationFrame(() => {
          activeBtn.scrollIntoView({ block: "nearest", inline: "nearest" });
        });
      }
    }
  }

  function renderSidebar() {
    const wb = state.workbook;
    const list = $("sheetNavList");
    const countEl = $("sidebarSheetCount");
    const footer = $("sidebarFooter");

    renderWorkbookBars();

    if (!wb || !wb.loaded) {
      countEl.textContent = "0";
      list.innerHTML = `<div class="sidebar-empty">${escapeHtml(t("noSheetsYet"))}</div>`;
      footer.classList.add("hidden");
      $("refreshWbBtn").classList.add("hidden");
      if ($("navOverviewBtn")) $("navOverviewBtn").classList.add("hidden");
      if ($("navCrossAnalyticsBtn")) $("navCrossAnalyticsBtn").classList.add("hidden");
      if ($("navHomeBtn")) $("navHomeBtn").classList.toggle("active", state.view === "welcome");
      return;
    }

    if ($("navOverviewBtn")) $("navOverviewBtn").classList.remove("hidden");
    if ($("navCrossAnalyticsBtn")) $("navCrossAnalyticsBtn").classList.remove("hidden");
    countEl.textContent = String(wb.sheet_count);
    footer.classList.remove("hidden");
    $("wbFilename").textContent = wb.filename || "workbook.xlsx";
    $("wbFilename").title = wb.filename || "";
    $("wbDirtyDot").classList.toggle("hidden", !wb.dirty);
    $("wbProviderBadge").textContent = (wb.provider || "excel").toUpperCase();
    $("wbLoadedTime").textContent = wb.loaded_at ? wb.loaded_at.slice(11, 16) : "";
    $("pushGraphBtn").classList.toggle("hidden", !wb.can_push_graph);
    $("refreshWbBtn").classList.toggle("hidden", !wb.source_url);
    if (wb.source_url) $("topUrlInput").value = wb.source_url;

    if ($("navHomeBtn")) $("navHomeBtn").classList.toggle("active", state.view === "welcome");
    $("navOverviewBtn").classList.toggle("active", state.view === "overview");
    if ($("navCrossAnalyticsBtn")) $("navCrossAnalyticsBtn").classList.toggle("active", state.view === "cross_analytics");

    list.innerHTML = "";
    wb.sheets.forEach((s, idx) => {
      const color = SHEET_COLORS[idx % SHEET_COLORS.length];
      const btn = document.createElement("button");
      btn.className = `nav-item ${state.view === "sheet" && state.activeSheet === s.name ? "active" : ""}`;
      const dashTag = s.is_dashboard ? `<span class="dash-sheet-pill" title="Dashboard">📊</span>` : "";
      btn.innerHTML = `
        <span class="sheet-dot" style="background:${color}"></span>
        <span class="nav-label" title="${escapeHtml(s.name)}">${escapeHtml(s.name)}</span>
        ${dashTag}
        <span class="nav-badge">${s.row_count}</span>
      `;
      btn.addEventListener("click", () => openSheetPage(s.name));
      list.appendChild(btn);
    });
  }

  function switchView(viewName) {
    state.view = viewName;
    $("welcomeView").classList.toggle("hidden", viewName !== "welcome");
    $("overviewView").classList.toggle("hidden", viewName !== "overview");
    if ($("crossAnalyticsView")) $("crossAnalyticsView").classList.toggle("hidden", viewName !== "cross_analytics");
    $("sheetView").classList.toggle("hidden", viewName !== "sheet");
    if ($("topUrlPopover")) $("topUrlPopover").classList.add("hidden");
    if (window.innerWidth <= 900 || viewName === "welcome") {
      $("sidebar").classList.add("collapsed");
    }
    syncSidebarBackdrop();
    renderSidebar();
  }

  function openView(viewName) {
    if (viewName === "overview") {
      if (state.workbook && state.workbook.loaded) {
        renderOverview();
        switchView("overview");
      } else {
        switchView("welcome");
      }
      return;
    }
    if (viewName === "cross_analytics") {
      if (state.workbook && state.workbook.loaded) {
        switchView("cross_analytics");
        if (window.CrossAnalyticsUI) window.CrossAnalyticsUI.loadAndRender();
      } else {
        switchView("welcome");
      }
      return;
    }
    switchView(viewName);
  }

  function refreshAfterWorkbookMutation(wb, { sheet = null, refreshView = true } = {}) {
    if (wb) state.workbook = wb;
    if (sheet && state.workbook && Array.isArray(state.workbook.sheets)) {
      const idx = state.workbook.sheets.findIndex((s) => s.name === sheet.name);
      if (idx >= 0) state.workbook.sheets[idx] = sheet;
    }
    renderSidebar();
    if (!refreshView) return;
    if (state.view === "overview") {
      renderOverview();
    } else if (state.view === "cross_analytics" && window.CrossAnalyticsUI) {
      window.CrossAnalyticsUI.loadAndRender({ keepState: true });
    } else if (state.view === "sheet" && state.activeSheet) {
      const meta = getSheetMeta(state.activeSheet);
      if (meta) {
        $("sheetStatsBadge").textContent = `${meta.row_count} ${t("rowsUnit")} × ${meta.col_count} ${t("colsUnit")}`;
      }
      if (state.activeTab === "data") fetchAndRenderSheetTable();
      else if (state.activeTab === "dashboard" && window.SmartDashboardUI) window.SmartDashboardUI.mount(state.activeSheet);
      else if (state.activeTab === "analytics") loadAndRenderAnalytics();
      else if (state.activeTab === "pivot") setupPivotControls();
      else if (state.activeTab === "charts") setupChartControls();
    }
  }

  // --- Workbook Loading ---

  async function loadFromUrl(url) {
    const clean = (url || "").trim();
    if (!clean) {
      showToast(state.lang === "ar" ? "يرجى لصق رابط ملف مايكروسوفت إكسل أولاً." : "Please paste a Microsoft Excel link first.", "warn");
      return;
    }
    setLoading(true);
    try {
      const wb = await api("/api/workbook/load-url", { method: "POST", body: { url: clean } });
      onWorkbookLoaded(wb);
      showToast(t("loadedSuccess", { sheets: wb.sheet_count }));
    } catch (err) {
      showToast(err.message, "error", 7500);
    } finally {
      setLoading(false);
    }
  }

  async function uploadFile(file) {
    if (!file) return;
    setLoading(true);
    try {
      const form = new FormData();
      form.append("file", file);
      const wb = await api("/api/workbook/upload", { method: "POST", body: form });
      onWorkbookLoaded(wb);
      showToast(t("loadedSuccess", { sheets: wb.sheet_count }));
    } catch (err) {
      showToast(err.message, "error", 6000);
    } finally {
      setLoading(false);
      $("fileUploadInput").value = "";
      $("heroFileInput").value = "";
    }
  }

  async function loadDemoWorkbook() {
    setLoading(true);
    try {
      const wb = await api("/api/workbook/load-demo", { method: "POST" });
      onWorkbookLoaded(wb);
      showToast(t("loadedSuccess", { sheets: wb.sheet_count }));
    } catch (err) {
      showToast(err.message, "error");
    } finally {
      setLoading(false);
    }
  }

  function getLocalizedTemplates() {
    const loc = state.lang === "en" ? "en" : "ar";
    const catalog = window.EXCEL_TEMPLATES_CATALOG || [];
    return catalog.map((tpl) => {
      const info = tpl[loc] || tpl.ar;
      return {
        id: tpl.id,
        icon: tpl.icon,
        color: tpl.color,
        title: info.title,
        category: info.category,
        desc: info.desc,
        filename: info.filename,
        sheet_count: info.sheets.length,
        sheets: info.sheets,
      };
    });
  }

  async function loadBlankTemplate(templateId, title = "") {
    setLoading(true);
    try {
      const wb = await api("/api/workbook/load-template", {
        method: "POST",
        body: { template_id: templateId, lang: state.lang },
      });
      onWorkbookLoaded(wb);
      showToast(t("templateLoadedMsg", { title: title || wb.filename, sheets: wb.sheet_count }));
    } catch (err) {
      showToast(err.message, "error");
    } finally {
      setLoading(false);
    }
  }

  function downloadBlankTemplate(templateId) {
    if (state.browserOnlyMode && window.BrowserWorkbookEngine) {
      window.BrowserWorkbookEngine.triggerTemplateExport(templateId, state.lang);
    } else {
      window.location.href = `/api/export/template/${encodeURIComponent(templateId)}?lang=${encodeURIComponent(state.lang)}`;
    }
  }

  function buildTemplateCardHtml(tpl) {
    const visibleSheets = tpl.sheets.slice(0, 3);
    const extraCount = Math.max(0, tpl.sheets.length - visibleSheets.length);
    const chips = visibleSheets
      .map((s) => `<span class="template-sheet-chip">${escapeHtml(s.name)}</span>`)
      .join("") + (extraCount > 0 ? `<span class="template-sheet-chip">+${extraCount}</span>` : "");
    const iconName = TEMPLATE_ICON_MAP[tpl.id] || "file";
    return `
      <div class="template-card">
        <div style="display:flex;flex-direction:column;gap:7px;">
          <div class="template-card-top">
            <span class="template-icon-badge ${escapeHtml(tpl.color)}">${svgIcon(iconName, 19)}</span>
            <div class="template-badges">
              <span class="count-pill">${escapeHtml(t("templateSheetsBadge", { count: tpl.sheet_count }))}</span>
            </div>
          </div>
          <div>
            <h3 class="template-card-title">${escapeHtml(tpl.title)}</h3>
            <p class="template-card-desc">${escapeHtml(tpl.desc)}</p>
          </div>
          <div class="template-sheets-chips">${chips}</div>
        </div>
        <div class="template-card-actions">
          <button type="button" class="btn btn-primary btn-sm btn-use-tpl" data-use-template="${escapeHtml(tpl.id)}" data-tpl-title="${escapeHtml(tpl.title)}">
            ${escapeHtml(t("useTemplateBtn"))}
          </button>
          <button type="button" class="btn btn-secondary btn-sm" data-dl-template="${escapeHtml(tpl.id)}" title="${escapeHtml(t("downloadBlankXlsx"))}">
            ${svgIcon("download", 14)} XLSX
          </button>
        </div>
      </div>
    `;
  }

  function bindTemplateCardActions(container, onUsedCallback = null) {
    if (!container) return;
    container.querySelectorAll("[data-use-template]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const id = btn.dataset.useTemplate;
        const title = btn.dataset.tplTitle || "";
        if (onUsedCallback) onUsedCallback();
        await loadBlankTemplate(id, title);
      });
    });
    container.querySelectorAll("[data-dl-template]").forEach((btn) => {
      btn.addEventListener("click", () => {
        downloadBlankTemplate(btn.dataset.dlTemplate);
      });
    });
  }

  function renderTemplatesGallery() {
    const grid = $("templatesGrid");
    if (!grid) return;
    const templates = getLocalizedTemplates();
    grid.innerHTML = templates.map(buildTemplateCardHtml).join("");
    bindTemplateCardActions(grid);
  }

  function openTemplatesModal() {
    const templates = getLocalizedTemplates();
    openModal({
      title: t("templatesModalTitle"),
      wide: true,
      bodyHtml: `
        <p class="muted-text" style="font-size:13px;">${escapeHtml(t("templatesSubtitle"))}</p>
        <div class="templates-modal-grid">
          ${templates.map(buildTemplateCardHtml).join("")}
        </div>
      `,
      onMount: (body, close) => {
        bindTemplateCardActions(body, close);
      },
      footerButtons: [{ label: t("close"), variant: "btn-ghost", onClick: (c) => c() }],
    });
  }

  function onWorkbookLoaded(wb) {
    bumpSheetRequestSeq();
    state.workbook = wb;
    state.sheetState = {};
    state.activeSheet = null;
    if (window.CrossAnalyticsUI && window.CrossAnalyticsUI.reset) window.CrossAnalyticsUI.reset();
    if (window.SmartDashboardUI && window.SmartDashboardUI.resetAll) window.SmartDashboardUI.resetAll();
    loadRecentLinks();
    if (wb && Array.isArray(wb.sheets) && wb.sheets.length === 1) {
      openSheetPage(wb.sheets[0].name, "data");
      return;
    }
    renderOverview();
    switchView("overview");
  }

  async function loadRecentLinks() {
    try {
      const data = await api("/api/history");
      const items = data.items || [];
      const box = $("recentLinksBox");
      const list = $("recentLinksList");
      if (!items.length) {
        box.classList.add("hidden");
        return;
      }
      box.classList.remove("hidden");
      list.innerHTML = "";
      items.forEach((item) => {
        const div = document.createElement("div");
        div.className = "recent-item";
        div.innerHTML = `
          <div class="recent-item-info">
            <div class="recent-item-name">${escapeHtml(item.filename || item.url)}</div>
            <div class="recent-item-meta">${escapeHtml((item.provider || "").toUpperCase())} • ${item.sheet_count || 0} ${t("totalSheets")} • ${escapeHtml(item.used_at || "")}</div>
          </div>
          <button class="icon-btn-sm danger" title="Remove">×</button>
        `;
        div.addEventListener("click", (e) => {
          if (e.target.closest("button")) return;
          $("heroUrlInput").value = item.url;
          $("topUrlInput").value = item.url;
          loadFromUrl(item.url);
        });
        div.querySelector("button").addEventListener("click", async (e) => {
          e.stopPropagation();
          await api("/api/history/delete", { method: "POST", body: { url: item.url } });
          loadRecentLinks();
        });
        list.appendChild(div);
      });
    } catch {
      // ignore
    }
  }

  // --- Overview Page ---

  function renderOverview() {
    const wb = state.workbook;
    if (!wb || !wb.loaded) return;

    $("overviewTitle").textContent = wb.filename || t("navOverview");
    $("overviewSubtitle").textContent = wb.source_url
      ? wb.source_url
      : `${(wb.provider || "").toUpperCase()} • ${wb.loaded_at || ""}`;

    $("overviewKpis").innerHTML = `
      <div class="kpi-card">
        <span class="kpi-label">${escapeHtml(t("totalSheets"))}</span>
        <span class="kpi-value">${wb.sheet_count}</span>
        <span class="kpi-sub">${escapeHtml(t("allSheetsPages"))}</span>
      </div>
      <div class="kpi-card">
        <span class="kpi-label">${escapeHtml(t("totalRows"))}</span>
        <span class="kpi-value">${wb.total_rows.toLocaleString()}</span>
        <span class="kpi-sub">${escapeHtml(t("rowsUnit"))}</span>
      </div>
      <div class="kpi-card">
        <span class="kpi-label">${escapeHtml(t("totalCells"))}</span>
        <span class="kpi-value">${wb.total_cells.toLocaleString()}</span>
        <span class="kpi-sub">Excel Grid</span>
      </div>
      <div class="kpi-card">
        <span class="kpi-label">${escapeHtml(t("sourceLabel"))}</span>
        <span class="kpi-value" style="font-size:18px;text-transform:uppercase">${escapeHtml(wb.provider || "Excel")}</span>
        <span class="kpi-sub">${escapeHtml(wb.loaded_at || "")}</span>
      </div>
    `;

    const cards = $("overviewSheetCards");
    cards.innerHTML = "";
    wb.sheets.forEach((s, idx) => {
      const color = SHEET_COLORS[idx % SHEET_COLORS.length];
      const previewCols = s.columns.slice(0, 5);
      const more = s.columns.length > 5 ? `<span class="col-chip">+${s.columns.length - 5}</span>` : "";
      const card = document.createElement("div");
      card.className = "sheet-overview-card";
      card.innerHTML = `
        <div class="sheet-card-top">
          <div class="sheet-card-name">
            <span class="sheet-dot" style="background:${color};width:11px;height:11px;"></span>
            <span>${escapeHtml(s.name)}</span>
          </div>
          <span class="count-pill">${s.row_count} ${t("rowsUnit")}</span>
        </div>
        <div class="muted-text">${s.col_count} ${t("colsUnit")} • ${s.numeric_columns.length} ${t("numericColsUnit")}</div>
        <div class="sheet-card-cols">
          ${previewCols.map((c) => `<span class="col-chip">${escapeHtml(c)}</span>`).join("")}
          ${more}
        </div>
      `;
      card.addEventListener("click", () => openSheetPage(s.name));
      cards.appendChild(card);
    });

    renderOverviewRecipes();
    setTimeout(renderOverviewChart, 40);
  }

  function buildDemoRecipesHtml(ar) {
    const wb = state.workbook;
    if (!wb || !wb.sheets) return "";
    const names = new Set(wb.sheets.map((s) => s.name));
    const hasDemoRelational = names.has("الطلبات") && names.has("العملاء") && names.has("كشف البنك للمطابقة");
    if (!hasDemoRelational) return "";

    return `
      <div class="recipes-banner-head">
        <div>
          <h3>${svgIcon("zap", 18)} ${ar ? "سيناريوهات جاهزة بضغطة زر واحدة (بديل معادلات إكسل المعقدة)" : "1-Click Smart Excel Workflows (Zero Formulas)"}</h3>
          <span class="muted-text">${ar ? "اضغط على أي سيناريو أدناه لتنفيذه فوراً وتوليد شيت النتائج أمامك:" : "Click any workflow card below to execute it live and inspect the generated sheet:"}</span>
        </div>
      </div>
      <div class="recipes-grid">
        <button type="button" class="recipe-card" data-recipe="lookup_orders_customers">
          <span class="recipe-card-title">${svgIcon("link", 16)} ${ar ? "ربط Lookup ذكي بشيت جديد" : "Smart XLOOKUP into New Sheet"}</span>
          <span class="recipe-card-desc">${ar ? "يربط شيت «الطلبات» مع «العملاء» تلقائياً عبر رمز العميل ويجلب (اسم العميل + التصنيف + رقم الهاتف) في شيت مدمج جديد." : "Joins 'الطلبات' with 'العملاء' by Customer ID and pulls Name, Tier & Phone into a new merged sheet."}</span>
        </button>
        <button type="button" class="recipe-card" data-recipe="reconcile_orders_bank">
          <span class="recipe-card-title">${svgIcon("compare", 16)} ${ar ? "مطابقة الفواتير مع كشف البنك" : "Bank Statement Reconciliation"}</span>
          <span class="recipe-card-desc">${ar ? "يقارن «الطلبات» مع «كشف البنك للمطابقة» ويكشف تلقائياً الفواتير غير المحصلة وفروقات العمولات والمبالغ بشيت مستقل." : "Compares Orders vs Bank Statement and flags missing invoices and exact amount discrepancies (Δ)."}</span>
        </button>
        <button type="button" class="recipe-card" data-recipe="rollup_customer_sales">
          <span class="recipe-card-title">${svgIcon("sigma", 16)} ${ar ? "ملخص SUMIFS تلقائي للعملاء" : "Auto SUMIFS Customer Rollup"}</span>
          <span class="recipe-card-desc">${ar ? "يحسب إجمالي المبيعات المدفوعة لكل عميل من شيت «الطلبات» ويولّد شيت تقرير مبيعات العملاء بضغطة زر." : "Calculates total paid revenue per customer from Orders into a new Customer Sales sheet."}</span>
        </button>
        <button type="button" class="recipe-card" data-recipe="filter_vip_overdue">
          <span class="recipe-card-title">${svgIcon("filter", 16)} ${ar ? "استخراج شيت الفواتير المتأخرة" : "Extract Overdue Invoices Sheet"}</span>
          <span class="recipe-card-desc">${ar ? "يستخرج كل الطلبات المتأخرة مرتبة تنازلياً حسب المبلغ في شيت متابعة مستقل فوراً." : "Extracts all overdue orders sorted descending into a dedicated follow-up sheet."}</span>
        </button>
      </div>
    `;
  }

  function bindRecipeButtons(container) {
    if (!container) return;
    container.querySelectorAll("[data-recipe]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const kind = btn.dataset.recipe;
        const ar = state.lang === "ar";
        try {
          if (kind === "lookup_orders_customers") {
            const res = await api(`/api/sheet/${encodeURIComponent("الطلبات")}/smart/lookup`, {
              method: "POST",
              body: {
                source_key: "رمز العميل",
                target_sheet: "العملاء",
                target_key: "رمز العميل",
                pull_columns: ["اسم العميل", "تصنيف العميل", "رقم الهاتف"],
                not_found_value: "غير مسجل",
                mode: "new_sheet",
                new_sheet_name: "الطلبات_مع_العملاء",
              },
            });
            state.workbook = res.workbook;
            showToast(ar ? `تم إنشاء الشيت «${res.target_sheet_name}» ومطابقة ${res.matched_rows} سجل بنجاح!` : `Created '${res.target_sheet_name}' (${res.matched_rows} matched)!`);
            openSheetPage(res.target_sheet_name, "data");
          } else if (kind === "reconcile_orders_bank") {
            const res = await api("/api/smart/compare-sheets", {
              method: "POST",
              body: {
                sheet_a: "الطلبات",
                key_a: "رقم الطلب",
                val_a: "صافي المبلغ",
                sheet_b: "كشف البنك للمطابقة",
                key_b: "رقم الطلب",
                val_b: "المبلغ بالبنك",
                only_differences: true,
                new_sheet_name: "فروقات_البنك_والطلبات",
              },
            });
            state.workbook = res.workbook;
            showToast(
              ar
                ? `تم كشف ${res.mismatches} فروقات بالمبلغ، ${res.only_in_a} غير محصلة بالبنك، و ${res.only_in_b} بالبنك فقط!`
                : `Found ${res.mismatches} value mismatches, ${res.only_in_a} missing in bank, ${res.only_in_b} bank-only!`
            );
            openSheetPage(res.new_sheet_name, "data");
          } else if (kind === "rollup_customer_sales") {
            const res = await api(`/api/sheet/${encodeURIComponent("العملاء")}/smart/rollup`, {
              method: "POST",
              body: {
                source_key: "رمز العميل",
                detail_sheet: "الطلبات",
                detail_key: "رمز العميل",
                agg: "sum",
                value_col: "صافي المبلغ",
                condition_col: "حالة الطلب",
                condition_op: "equals",
                condition_val: "مدفوعة",
                result_col_name: "إجمالي المبيعات المدفوعة",
                mode: "new_sheet",
                new_sheet_name: "مبيعات_العملاء_المدفوعة",
              },
            });
            state.workbook = res.workbook;
            showToast(ar ? `تم توليد شيت «${res.target_sheet_name}» بنجاح!` : `Generated '${res.target_sheet_name}'!`);
            openSheetPage(res.target_sheet_name, "data");
          } else if (kind === "filter_vip_overdue") {
            const res = await api(`/api/sheet/${encodeURIComponent("الطلبات")}/smart/filter-to-sheet`, {
              method: "POST",
              body: {
                filters: [{ column: "حالة الطلب", op: "equals", value: "متأخرة" }],
                filter_logic: "and",
                sort_by: "صافي المبلغ",
                sort_dir: "desc",
                new_sheet_name: "الطلبات_المتأخرة_للمتابعة",
              },
            });
            state.workbook = res.workbook;
            showToast(ar ? `تم استخراج ${res.extracted_rows} طلب متأخر في شيت «${res.new_sheet_name}»!` : `Extracted ${res.extracted_rows} rows into '${res.new_sheet_name}'!`);
            openSheetPage(res.new_sheet_name, "data");
          }
        } catch (err) {
          showToast(err.message, "error");
        }
      });
    });
  }

  function renderOverviewRecipes() {
    const box = $("overviewRecipesBox");
    if (!box) return;
    const ar = state.lang === "ar";
    const wb = state.workbook;
    if (wb && wb.provider === "template" && wb.sheets && wb.sheets.length) {
      const firstSheet = wb.sheets[0].name;
      box.classList.remove("hidden");
      box.innerHTML = `
        <div class="recipes-banner-head" style="align-items:center;justify-content:space-between;flex-wrap:wrap;gap:12px;">
          <div>
            <h3>${svgIcon("file", 18)} ${ar ? "قالب فارغ جاهز للعمل — ابدأ بإدخال بياناتك أو حمّله كملف إكسل" : "Ready Blank Template — Start Entering Data or Download .xlsx"}</h3>
            <span class="muted-text">${ar ? "تم تجهيز جميع الشيتات والأعمدة تلقائياً بدون بيانات مسبقة. يمكنك الإضافة فوراً من أي شيت:" : "All sheets and columns are ready with zero pre-filled rows. Jump right into your first sheet:"}</span>
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <button type="button" id="tplQuickAddFirstBtn" class="btn btn-primary btn-sm">
              + ${ar ? `إضافة أول سجل في «${escapeHtml(firstSheet)}»` : `Add First Row in '${escapeHtml(firstSheet)}'`}
            </button>
            <button type="button" id="tplBrowseOthersBtn" class="btn btn-secondary btn-sm">
              ${ar ? "قوالب أخرى" : "Other Templates"}
            </button>
          </div>
        </div>
      `;
      const addFirstBtn = box.querySelector("#tplQuickAddFirstBtn");
      if (addFirstBtn) {
        addFirstBtn.addEventListener("click", () => {
          openSheetPage(firstSheet, "data");
          setTimeout(() => openRowModal(null), 120);
        });
      }
      const othersBtn = box.querySelector("#tplBrowseOthersBtn");
      if (othersBtn) othersBtn.addEventListener("click", openTemplatesModal);
      return;
    }

    const html = buildDemoRecipesHtml(ar);
    if (!html) {
      box.classList.add("hidden");
      return;
    }
    box.classList.remove("hidden");
    box.innerHTML = html;
    bindRecipeButtons(box);
  }

  function renderOverviewChart() {
    const wb = state.workbook;
    if (!wb || !wb.sheets) return;
    const items = wb.sheets.map((s) => ({ label: s.name, value: s.row_count }));
    window.ExcelCharts.render($("overviewChartContainer"), { type: "bar", items });
  }

  // --- Dedicated Sheet Page ---

  function openSheetPage(sheetName, defaultTab = "data", opts = {}) {
    const meta = getSheetMeta(sheetName);
    if (!meta) return;

    bumpSheetRequestSeq();
    state.activeSheet = sheetName;
    if (opts && opts.smartTool) state.activeSmartTool = opts.smartTool;
    if (opts && opts.smartPrefill) state.pendingSmartPrefill = opts.smartPrefill;

    const idx = state.workbook.sheets.findIndex((s) => s.name === sheetName);
    const color = SHEET_COLORS[Math.max(idx, 0) % SHEET_COLORS.length];

    $("activeSheetIcon").style.background = color;
    $("activeSheetIcon").textContent = getSheetMonogram(sheetName);
    $("sheetPageTitle").textContent = sheetName;

    const st = getSheetState(sheetName);
    $("sheetSearchInput").value = st.search;
    $("pageSizeSelect").value = String(st.pageSize);

    switchView("sheet");
    if (window.innerWidth <= 768) {
      $("sidebar").classList.add("collapsed");
    }
    switchSheetTab(defaultTab);
  }

  const INSIGHTS_TABS = new Set(["dashboard", "charts", "pivot", "analytics"]);

  function switchSheetTab(tabName) {
    state.activeTab = tabName;
    const isInsights = INSIGHTS_TABS.has(tabName);
    if (isInsights) {
      state.lastInsightsTab = tabName;
    }
    document.querySelectorAll(".tab-btn").forEach((b) => {
      b.classList.toggle("active", b.dataset.tab === tabName);
    });
    if ($("modeInsightsBtn")) {
      $("modeInsightsBtn").classList.toggle("active", isInsights);
    }
    if ($("insightsSubBar")) {
      $("insightsSubBar").classList.toggle("hidden", !isInsights);
    }
    if ($("inlineEditTipChip")) {
      const dismissed = localStorage.getItem("ep_hide_edit_tip") === "1";
      $("inlineEditTipChip").classList.toggle("hidden", dismissed || tabName !== "data");
    }

    $("tabData").classList.toggle("hidden", tabName !== "data");
    if ($("tabDashboard")) $("tabDashboard").classList.toggle("hidden", tabName !== "dashboard");
    if ($("tabSmart")) $("tabSmart").classList.toggle("hidden", tabName !== "smart");
    $("tabAnalytics").classList.toggle("hidden", tabName !== "analytics");
    $("tabPivot").classList.toggle("hidden", tabName !== "pivot");
    $("tabCharts").classList.toggle("hidden", tabName !== "charts");

    if (tabName === "data") fetchAndRenderSheetTable();
    else if (tabName === "dashboard" && window.SmartDashboardUI) window.SmartDashboardUI.mount(state.activeSheet);
    else if (tabName === "smart") renderSmartToolsTab();
    else if (tabName === "analytics") loadAndRenderAnalytics();
    else if (tabName === "pivot") setupPivotControls();
    else if (tabName === "charts") setupChartControls();
  }

  // --- TAB 1: Sheet Table & CRUD ---

  async function fetchAndRenderSheetTable() {
    const sheetName = state.activeSheet;
    if (!sheetName) return;
    const seq = ++requestSeq.table;
    const st = getSheetState(sheetName);

    try {
      const data = await api(`/api/sheet/${encodeURIComponent(sheetName)}/query`, {
        method: "POST",
        body: {
          search: st.search,
          filters: st.filters,
          filter_logic: st.filterLogic || "and",
          sort_by: st.sortBy,
          sort_dir: st.sortDir,
          page: st.page,
          page_size: st.pageSize,
        },
      });
      if (seq !== requestSeq.table || state.activeSheet !== sheetName) return;
      state.lastQueryResult = data;

      // Sync sheet metadata in workbook overview
      const idx = state.workbook.sheets.findIndex((s) => s.name === sheetName);
      if (idx >= 0) state.workbook.sheets[idx] = data.sheet;

      $("sheetStatsBadge").textContent = `${data.total_rows} ${t("rowsUnit")} × ${data.sheet.col_count} ${t("colsUnit")}`;
      $("undoBtn").disabled = !data.sheet.can_undo;
      $("redoBtn").disabled = !data.sheet.can_redo;

      renderActiveFiltersBar(st);
      renderDataTable(data, st);
      renderSidebar();
    } catch (err) {
      if (seq !== requestSeq.table || state.activeSheet !== sheetName) return;
      showToast(err.message, "error");
    }
  }

  function formatFilterOp(op) {
    const map = {
      contains: state.lang === "ar" ? "يحتوي" : "contains",
      not_contains: state.lang === "ar" ? "لا يحتوي" : "!contains",
      in_list: state.lang === "ar" ? "ضمن" : "in",
      between: state.lang === "ar" ? "بين" : "between",
      equals: "=",
      not_equals: "≠",
      gt: ">",
      gte: "≥",
      lt: "<",
      lte: "≤",
      empty: state.lang === "ar" ? "فارغ" : "is empty",
      not_empty: state.lang === "ar" ? "غير فارغ" : "is not empty",
    };
    return map[op] || op;
  }

  function renderActiveFiltersBar(st) {
    const bar = $("activeFiltersBar");
    const badge = $("filterCountBadge");
    const hasSearch = Boolean((st.search || "").trim());
    if (!st.filters.length && !hasSearch) {
      bar.classList.add("hidden");
      badge.classList.add("hidden");
      return;
    }
    badge.classList.toggle("hidden", !st.filters.length);
    badge.textContent = String(st.filters.length);
    bar.classList.remove("hidden");
    bar.innerHTML = "";

    if (st.filters.length >= 2) {
      const logicBtn = document.createElement("button");
      logicBtn.type = "button";
      logicBtn.className = "btn btn-ghost btn-sm";
      logicBtn.style.height = "26px";
      logicBtn.style.fontSize = "11.5px";
      const isOr = (st.filterLogic || "and") === "or";
      logicBtn.textContent = isOr
        ? (state.lang === "ar" ? "المنطق: أي شرط (OR)" : "Match: ANY (OR)")
        : (state.lang === "ar" ? "المنطق: كل الشروط (AND)" : "Match: ALL (AND)");
      logicBtn.addEventListener("click", () => {
        st.filterLogic = isOr ? "and" : "or";
        st.page = 1;
        fetchAndRenderSheetTable();
      });
      bar.appendChild(logicBtn);
    }

    st.filters.forEach((f, idx) => {
      const chip = document.createElement("span");
      chip.className = "filter-chip";
      const hasVal = f.op !== "empty" && f.op !== "not_empty";
      const valStr = f.op === "between" ? `${f.value ?? ""} .. ${f.value2 ?? ""}` : `${f.value ?? ""}`;
      const valHtml = hasVal ? ` <bdi>${escapeHtml(valStr)}</bdi>` : "";
      chip.innerHTML = `<span><bdi>${escapeHtml(f.column)}</bdi> <bdi>${escapeHtml(formatFilterOp(f.op))}</bdi>${valHtml}</span><button type="button" aria-label="Remove filter">×</button>`;
      chip.querySelector("button").addEventListener("click", () => {
        st.filters.splice(idx, 1);
        st.page = 1;
        fetchAndRenderSheetTable();
      });
      bar.appendChild(chip);
    });

    // 1-Click Extract Current Filtered View as a Brand-New Sheet!
    const saveSheetBtn = document.createElement("button");
    saveSheetBtn.type = "button";
    saveSheetBtn.className = "btn btn-primary btn-sm";
    saveSheetBtn.style.height = "27px";
    saveSheetBtn.style.fontSize = "11.5px";
    saveSheetBtn.textContent = state.lang === "ar" ? "حفظ النتائج كشيت جديد ↗" : "Save Filtered as New Sheet ↗";
    saveSheetBtn.addEventListener("click", () => {
      openPromptModal({
        title: state.lang === "ar" ? "استخراج النتائج المفلترة في شيت جديد" : "Extract Filtered Results to New Sheet",
        label: state.lang === "ar" ? "اسم الشيت الجديد:" : "New sheet name:",
        initialValue: state.lang === "ar" ? `تصفية_${state.activeSheet}` : `Filtered_${state.activeSheet}`,
        onSubmit: async (newSheetName) => {
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/smart/filter-to-sheet`, {
              method: "POST",
              body: {
                search: st.search,
                filters: st.filters,
                filter_logic: st.filterLogic || "and",
                sort_by: st.sortBy,
                sort_dir: st.sortDir,
                new_sheet_name: newSheetName,
              },
            });
            state.workbook = res.workbook;
            showToast(
              state.lang === "ar"
                ? `تم استخراج ${res.extracted_rows} سجل في الشيت الجديد «${res.new_sheet_name}»!`
                : `Extracted ${res.extracted_rows} row(s) into '${res.new_sheet_name}'!`
            );
            openSheetPage(res.new_sheet_name, "data");
          } catch (err) {
            showToast(err.message, "error");
          }
        },
      });
    });
    bar.appendChild(saveSheetBtn);
  }

  function updateBulkBar(st) {
    const bar = $("bulkBar");
    const cnt = st.selectedIds.size;
    if (cnt === 0) {
      bar.classList.add("hidden");
    } else {
      bar.classList.remove("hidden");
      $("bulkSelectedText").textContent = t("selectedRowsCount", { count: cnt });
    }
  }

  function formatSmartCellHtml(rawVal, col, meta) {
    if (rawVal === null || rawVal === undefined) return "";
    const trimmed = String(rawVal).trim();
    if (trimmed === "") return "";

    const fmtSpec = meta && meta.column_formats ? meta.column_formats[col] : null;
    const ctype = getEffectiveColumnType(meta, col);

    if (fmtSpec && (fmtSpec.type !== "text" || fmtSpec.custom_prefix || fmtSpec.custom_suffix)) {
      return escapeHtml(formatCellDisplay(rawVal, col, meta));
    }

    if (isNumericType(ctype) && !Number.isNaN(Number(trimmed))) {
      return escapeHtml(formatCellDisplay(rawVal, col, meta));
    }

    const low = trimmed.toLowerCase();
    const okSet = new Set(["مدفوعة", "متطابق", "نشط", "متوفر", "معتمد", "ممتاز", "تحصيل مطابق", "paid", "matched", "active", "in stock", "approved"]);
    const warnSet = new Set(["قيد الانتظار", "قيد المراجعة", "في إجازة", "منخفض", "ذهبي", "جيد جداً", "يحتاج متابعة", "اختلاف في القيمة", "pending", "low", "value mismatch"]);
    const errSet = new Set(["متأخرة", "ملغاة", "نفد", "غير مسجل", "overdue", "cancelled", "out of stock", "not found"]);
    const infoSet = new Set(["vip", "جديد", "فضي"]);

    if (okSet.has(low)) return `<span class="status-badge ok">${escapeHtml(trimmed)}</span>`;
    if (warnSet.has(low)) return `<span class="status-badge warn">${escapeHtml(trimmed)}</span>`;
    if (errSet.has(low) || low.startsWith("موجود في (") || low.startsWith("only in ")) {
      return `<span class="status-badge err">${escapeHtml(trimmed)}</span>`;
    }
    if (infoSet.has(low)) return `<span class="status-badge info">${escapeHtml(trimmed)}</span>`;
    return escapeHtml(trimmed);
  }

  function typeBadgeSymbol(ctype, fmtSpec = null) {
    const effective = (fmtSpec && fmtSpec.type) || ctype || "text";
    if (effective === "currency") return (fmtSpec && fmtSpec.currency_symbol) || "$";
    if (effective === "percentage") return "%";
    if (effective === "integer") return "#";
    if (effective === "number") return "123";
    if (effective === "datetime") return "DT";
    if (effective === "date") return "📅";
    if (effective === "boolean") return "✓";
    if (effective === "email") return "@";
    return "Aa";
  }

  function renderDataTable(data, st) {
    const allCols = data.sheet.columns || [];
    const visibleCols = allCols.filter((c) => !st.hiddenCols.has(c));
    const colTypes = data.sheet.column_types || {};
    const colFormats = data.sheet.column_formats || {};

    // Header
    const thead = $("tableHead");
    const allPageIds = data.rows.map((r) => r._id);
    const allChecked = allPageIds.length > 0 && allPageIds.every((id) => st.selectedIds.has(id));

    thead.innerHTML = `
      <tr>
        <th style="width:38px;text-align:center;">
          <input type="checkbox" id="selectAllRowsChk" ${allChecked ? "checked" : ""} />
        </th>
        <th style="width:46px;color:var(--text-faint);">#</th>
        ${visibleCols
          .map((col) => {
            const isSorted = st.sortBy === col;
            const arrow = isSorted ? (st.sortDir === "asc" ? "▲" : "▼") : "";
            const fmtSpec = colFormats[col] || null;
            const ctype = (fmtSpec && fmtSpec.type) || colTypes[col] || "text";
            return `
              <th class="sortable" data-col="${escapeHtml(col)}">
                <div class="th-inner">
                  <span>${escapeHtml(col)}</span>
                  <button type="button" class="type-tag type-tag-btn ${fmtSpec ? "formatted" : ""}" data-format-col="${escapeHtml(col)}" title="${escapeHtml(t("colFormatClickTip"))}">${escapeHtml(typeBadgeSymbol(ctype, fmtSpec))}</button>
                  ${arrow ? `<span class="sort-indicator">${arrow}</span>` : ""}
                </div>
              </th>
            `;
          })
          .join("")}
        <th class="row-actions-cell">${state.lang === "ar" ? "عمليات" : "Actions"}</th>
      </tr>
    `;

    // Column Format button click handlers (must stopPropagation so it doesn't trigger sort!)
    thead.querySelectorAll(".type-tag-btn").forEach((btn) => {
      btn.addEventListener("click", (e) => {
        e.stopPropagation();
        if (window.ColumnFormatUI && typeof window.ColumnFormatUI.open === "function") {
          window.ColumnFormatUI.open(state.activeSheet, btn.dataset.formatCol);
        }
      });
    });

    // Sort click handlers
    thead.querySelectorAll("th.sortable").forEach((th) => {
      th.addEventListener("click", () => {
        const col = th.dataset.col;
        if (st.sortBy === col) {
          if (st.sortDir === "asc") st.sortDir = "desc";
          else {
            st.sortBy = null;
            st.sortDir = "asc";
          }
        } else {
          st.sortBy = col;
          st.sortDir = "asc";
        }
        st.page = 1;
        fetchAndRenderSheetTable();
      });
    });

    const selectAllChk = $("selectAllRowsChk");
    if (selectAllChk) {
      selectAllChk.addEventListener("change", () => {
        allPageIds.forEach((id) => {
          if (selectAllChk.checked) st.selectedIds.add(id);
          else st.selectedIds.delete(id);
        });
        renderDataTable(data, st);
      });
    }

    // Body
    const tbody = $("tableBody");
    if (!data.rows.length) {
      if (data.total_rows === 0) {
        tbody.innerHTML = `
          <tr>
            <td colspan="${visibleCols.length + 3}" style="text-align:center;padding:38px;color:var(--text-muted);">
              <div style="margin-bottom:12px;">${escapeHtml(t("emptySheetMsg"))}</div>
              <div style="display:inline-flex;gap:8px;flex-wrap:wrap;justify-content:center;">
                <button type="button" id="emptySheetAddRowBtn" class="btn btn-primary btn-sm">+ ${escapeHtml(t("addRow"))}</button>
                <button type="button" id="emptySheetPasteBtn" class="btn btn-secondary btn-sm">${escapeHtml(t("pasteFromExcel"))}</button>
              </div>
            </td>
          </tr>`;
        const emptyAddBtn = tbody.querySelector("#emptySheetAddRowBtn");
        if (emptyAddBtn) emptyAddBtn.addEventListener("click", () => openRowModal(null));
        const emptyPasteBtn = tbody.querySelector("#emptySheetPasteBtn");
        if (emptyPasteBtn) {
          emptyPasteBtn.addEventListener("click", () => {
            if (window.ExcelPasteUI) window.ExcelPasteUI.open();
          });
        }
      } else {
        tbody.innerHTML = `<tr><td colspan="${visibleCols.length + 3}" style="text-align:center;padding:34px;color:var(--text-muted);">${escapeHtml(t("noDataFound"))}</td></tr>`;
      }
    } else {
      tbody.innerHTML = "";
      const startIndex = (data.page - 1) * data.page_size;

      data.rows.forEach((row, rIdx) => {
        const tr = document.createElement("tr");
        const checked = st.selectedIds.has(row._id);

        let html = `
          <td style="text-align:center;"><input type="checkbox" class="row-chk" data-id="${row._id}" ${checked ? "checked" : ""} /></td>
          <td style="color:var(--text-faint);font-variant-numeric:tabular-nums;">${startIndex + rIdx + 1}</td>
        `;

        visibleCols.forEach((col) => {
          const val = row.values[col];
          const trimmedVal = String(val ?? "").trim();
          const effType = getEffectiveColumnType(data.sheet, col);
          const isNum = isNumericType(effType) && trimmedVal !== "" && !Number.isNaN(Number(trimmedVal));
          const cellInner = formatSmartCellHtml(val, col, data.sheet);
          const cellTitle = trimmedVal === "" ? "" : formatCellDisplay(val, col, data.sheet);
          html += `<td class="editable-cell ${isNum ? "num-cell" : ""}" data-row-id="${row._id}" data-col="${escapeHtml(col)}" title="${escapeHtml(cellTitle)}">${cellInner}</td>`;
        });

        html += `
          <td class="row-actions-cell">
            <div class="row-actions">
              <button class="icon-btn-sm edit-row-btn" title="${state.lang === "ar" ? "تعديل" : "Edit"}" aria-label="${state.lang === "ar" ? "تعديل" : "Edit"}">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>
              </button>
              <button class="icon-btn-sm dup-row-btn" title="${state.lang === "ar" ? "نسخ السجل" : "Duplicate"}" aria-label="${state.lang === "ar" ? "نسخ السجل" : "Duplicate"}">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>
              </button>
              <button class="icon-btn-sm danger del-row-btn" title="${state.lang === "ar" ? "حذف" : "Delete"}" aria-label="${state.lang === "ar" ? "حذف" : "Delete"}">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6M14 11v6"/></svg>
              </button>
            </div>
          </td>
        `;

        tr.innerHTML = html;

        // Checkbox handler
        tr.querySelector(".row-chk").addEventListener("change", (e) => {
          if (e.target.checked) st.selectedIds.add(row._id);
          else st.selectedIds.delete(row._id);
          updateBulkBar(st);
        });

        // Double-click inline cell edit
        tr.querySelectorAll(".editable-cell").forEach((td) => {
          td.addEventListener("dblclick", () => startInlineEdit(td, row));
        });

        // Row action buttons
        tr.querySelector(".edit-row-btn").addEventListener("click", () => openRowModal(row));
        tr.querySelector(".dup-row-btn").addEventListener("click", async () => {
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/rows/${row._id}/duplicate`, { method: "POST" });
            if (res.workbook) state.workbook = res.workbook;
            showToast(t("savedSuccess"));
            fetchAndRenderSheetTable();
          } catch (err) {
            showToast(err.message, "error");
          }
        });
        tr.querySelector(".del-row-btn").addEventListener("click", async () => {
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/rows/delete`, {
              method: "POST",
              body: { row_ids: [row._id] },
            });
            if (res.workbook) state.workbook = res.workbook;
            st.selectedIds.delete(row._id);
            showToast(t("deletedSuccess"));
            fetchAndRenderSheetTable();
          } catch (err) {
            showToast(err.message, "error");
          }
        });

        tbody.appendChild(tr);
      });
    }

    // Sticky Footer Totals Row
    const tfoot = $("tableFoot");
    const totals = data.filtered_totals || {};
    if (Object.keys(totals).length > 0 && data.rows.length > 0) {
      tfoot.innerHTML = `
        <tr>
          <td></td>
          <td>Σ</td>
          ${visibleCols
            .map((col) => {
              const stat = totals[col];
              if (!stat) return `<td></td>`;
              return `
                <td class="num-cell">
                  <span>${t("sumShort")}: ${escapeHtml(formatMetricDisplay(stat.sum, col, data.sheet))}</span>
                  <span class="foot-sub">${t("avgShort")}: ${escapeHtml(formatMetricDisplay(stat.avg, col, data.sheet))}</span>
                </td>
              `;
            })
            .join("")}
          <td></td>
        </tr>
      `;
    } else {
      tfoot.innerHTML = "";
    }

    // Pagination info
    const from = data.filtered_rows === 0 ? 0 : (data.page - 1) * data.page_size + 1;
    const to = Math.min(data.page * data.page_size, data.filtered_rows);
    $("tableInfoText").textContent = t("showingRows", {
      from,
      to,
      filtered: data.filtered_rows,
      total: data.total_rows,
    });
    $("pageIndicator").textContent = `${data.page} / ${data.total_pages}`;
    $("prevPageBtn").disabled = data.page <= 1;
    $("nextPageBtn").disabled = data.page >= data.total_pages;

    updateBulkBar(st);
  }

  function startInlineEdit(td, row) {
    if (td.classList.contains("editing")) return;
    localStorage.setItem("ep_hide_edit_tip", "1");
    if ($("inlineEditTipChip")) $("inlineEditTipChip").classList.add("hidden");
    const col = td.dataset.col;
    const oldVal = row.values[col] ?? "";
    const originalHtml = td.innerHTML;
    td.classList.add("editing");
    td.innerHTML = `<input class="inline-edit-input" type="text" value="${escapeHtml(oldVal)}" />`;
    const input = td.querySelector("input");
    input.focus();
    input.select();

    let finished = false;
    function restoreOriginal() {
      td.classList.remove("editing");
      td.innerHTML = originalHtml;
    }

    async function commit() {
      if (finished) return;
      finished = true;
      const newVal = input.value;
      if (String(newVal) === String(oldVal)) {
        restoreOriginal();
        return;
      }
      try {
        await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/rows/${row._id}/cell`, {
          method: "PATCH",
          body: { column: col, value: newVal },
        });
        state.workbook.dirty = true;
        showToast(t("savedSuccess"), "success", 2000);
        fetchAndRenderSheetTable();
      } catch (err) {
        showToast(err.message, "error");
        restoreOriginal();
      }
    }

    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        commit();
      } else if (e.key === "Escape") {
        finished = true;
        restoreOriginal();
      }
    });
    input.addEventListener("blur", commit);
  }

  // --- Modals for CRUD, Columns, Filters, Cleaning, Sheets, MS Graph ---

  function openRowModal(existingRow = null) {
    const meta = getSheetMeta(state.activeSheet);
    if (!meta) return;
    const isEdit = Boolean(existingRow);

    const fieldsHtml = meta.columns
      .map((col, idx) => {
        const val = isEdit ? existingRow.values[col] ?? "" : "";
        const valStr = String(val).trim();
        const fmtSpec = (meta.column_formats || {})[col] || null;
        const ctype = getEffectiveColumnType(meta, col);
        const hasTime = /\d{1,2}:\d{2}/.test(valStr) || (valStr.includes("T") && valStr.length > 10);
        const isPlainIsoDate = /^\d{4}-\d{2}-\d{2}$/.test(valStr);
        // Never use type="date" for datetime or non-ISO values so timestamps are never blanked out!
        const inputType = ctype === "date" && !hasTime && (!valStr || isPlainIsoDate) ? "date" : "text";
        const placeholder = ctype === "datetime" ? "YYYY-MM-DD HH:mm:ss" : "";
        return `
          <div class="form-group">
            <label for="rowField_${idx}">${escapeHtml(col)} <span class="type-tag">${escapeHtml(typeBadgeSymbol(ctype, fmtSpec))}</span></label>
            <input id="rowField_${idx}" data-col="${escapeHtml(col)}" class="input" type="${inputType}" value="${escapeHtml(val)}" ${placeholder ? `placeholder="${placeholder}"` : ""} />
          </div>
        `;
      })
      .join("");

    openModal({
      title: isEdit ? t("editRowTitle") : t("addRowTitle"),
      bodyHtml: `<div class="form-grid-2">${fieldsHtml}</div>`,
      footerButtons: [
        { label: t("cancel"), variant: "btn-ghost", onClick: (close) => close() },
        {
          label: t("save"),
          variant: "btn-primary",
          onClick: async (close) => {
            const values = {};
            $("modalBody")
              .querySelectorAll("input[data-col]")
              .forEach((inp) => {
                values[inp.dataset.col] = inp.value;
              });
            try {
              if (isEdit) {
                await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/rows/${existingRow._id}`, {
                  method: "PUT",
                  body: { values },
                });
                state.workbook.dirty = true;
              } else {
                const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/rows`, {
                  method: "POST",
                  body: { values },
                });
                if (res.workbook) state.workbook = res.workbook;
              }
              close();
              showToast(t("savedSuccess"));
              fetchAndRenderSheetTable();
            } catch (err) {
              showToast(err.message, "error");
            }
          },
        },
      ],
    });
  }

  function openAddColumnModal() {
    const meta = getSheetMeta(state.activeSheet);
    if (!meta) return;
    const colChips = meta.columns
      .map((c) => `<button type="button" class="col-chip formula-col-chip" data-col="${escapeHtml(c)}" style="cursor:pointer;">[${escapeHtml(c)}]</button>`)
      .join("");

    openModal({
      title: state.lang === "ar" ? "إضافة عمود جديد أو عمود بمعادلة" : "Add Column or Computed Formula Column",
      bodyHtml: `
        <div class="form-group">
          <label>${state.lang === "ar" ? "اسم العمود الجديد" : "New Column Name"}</label>
          <input id="newColName" class="input" placeholder="${state.lang === "ar" ? "مثال: الضريبة أو صافي الربح" : "e.g. Tax or Net Profit"}" />
        </div>
        <div class="form-group">
          <label>${state.lang === "ar" ? "القيمة الافتراضية (اختياري للعمود العادي)" : "Default Value (optional for regular column)"}</label>
          <input id="newColDefault" class="input" placeholder="0" />
        </div>
        <div class="tool-section">
          <h4>${state.lang === "ar" ? "أو احسب القيمة تلقائياً بمعادلة (اختياري)" : "Or Compute Automatically via Formula (optional)"}</h4>
          <input id="newColFormula" class="input" dir="ltr" placeholder="round([Total] * 1.15, 2)" />
          <div class="muted-text">${state.lang === "ar" ? "اضغط على أي عمود لإدراجه في المعادلة (يدعم + - * / () round abs min max):" : "Click any column to insert into formula (supports + - * / () round abs min max):"}</div>
          <div style="display:flex;flex-wrap:wrap;gap:6px;">${colChips}</div>
        </div>
      `,
      onMount: (body) => {
        const formulaInp = body.querySelector("#newColFormula");
        body.querySelectorAll(".formula-col-chip").forEach((chip) => {
          chip.addEventListener("click", () => {
            formulaInp.value += (formulaInp.value ? " " : "") + `[${chip.dataset.col}]`;
            formulaInp.focus();
          });
        });
      },
      footerButtons: [
        { label: t("cancel"), variant: "btn-ghost", onClick: (c) => c() },
        {
          label: t("save"),
          variant: "btn-primary",
          onClick: async (close) => {
            const name = $("newColName").value.trim();
            const default_value = $("newColDefault").value;
            const formula = $("newColFormula").value.trim() || null;
            if (!name) return showToast(state.lang === "ar" ? "أدخل اسم العمود" : "Enter column name", "warn");
            try {
              const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/columns`, {
                method: "POST",
                body: { name, default_value, formula },
              });
              if (res.workbook) state.workbook = res.workbook;
              close();
              showToast(t("savedSuccess"));
              fetchAndRenderSheetTable();
            } catch (err) {
              showToast(err.message, "error");
            }
          },
        },
      ],
    });
  }

  function openFilterModal() {
    const meta = getSheetMeta(state.activeSheet);
    const st = getSheetState(state.activeSheet);
    if (!meta) return;
    const ar = state.lang === "ar";

    const colOptions = meta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    openModal({
      title: ar ? "تصفية ذكية (أو استخراج في شيت جديد)" : "Smart Filter (& Extract to New Sheet)",
      bodyHtml: `
        <div class="form-group">
          <label>${t("colName")}</label>
          <select id="fltCol" class="input">${colOptions}</select>
        </div>
        <div class="form-group">
          <label>${ar ? "الشرط" : "Condition"}</label>
          <select id="fltOp" class="input">
            <option value="contains">${ar ? "يحتوي على (Contains)" : "Contains"}</option>
            <option value="not_contains">${ar ? "لا يحتوي على" : "Does not contain"}</option>
            <option value="equals">${ar ? "يساوي (=)" : "Equals (=)"}</option>
            <option value="not_equals">${ar ? "لا يساوي (≠)" : "Not equals (≠)"}</option>
            <option value="in_list">${ar ? "ضمن قائمة قيم مفصولة بفاصلة (بغداد, أربيل)" : "In comma-separated list (A, B, C)"}</option>
            <option value="between">${ar ? "بين قيمتين (من .. إلى)" : "Between two values (Min .. Max)"}</option>
            <option value="gt">${ar ? "أكبر من (>)" : "Greater than (>)"}</option>
            <option value="gte">${ar ? "أكبر أو يساوي (≥)" : "Greater or equal (≥)"}</option>
            <option value="lt">${ar ? "أصغر من (<)" : "Less than (<)"}</option>
            <option value="lte">${ar ? "أصغر أو يساوي (≤)" : "Less or equal (≤)"}</option>
            <option value="empty">${ar ? "فارغ (Empty)" : "Is empty"}</option>
            <option value="not_empty">${ar ? "غير فارغ (Not Empty)" : "Is not empty"}</option>
          </select>
        </div>
        <div class="form-group" id="fltValWrap">
          <label>${ar ? "القيمة" : "Value"}</label>
          <input id="fltVal" class="input" placeholder="${ar ? "اكتب القيمة أو اختر من المقترحات أدناه" : "Enter value or pick below"}" />
          <div id="fltSamples" class="sample-chips"></div>
        </div>
        <div class="form-group hidden" id="fltVal2Wrap">
          <label>${ar ? "القيمة الثانية (إلى)" : "Second Value (To)"}</label>
          <input id="fltVal2" class="input" placeholder="..." />
        </div>
        <div class="form-group">
          <label>${ar ? "عند وجود أكثر من شرط" : "Multiple Filters Logic"}</label>
          <select id="fltLogic" class="input">
            <option value="and" ${(st.filterLogic || "and") === "and" ? "selected" : ""}>${ar ? "تحقق كل الشروط معاً (AND)" : "Match ALL filters (AND)"}</option>
            <option value="or" ${st.filterLogic === "or" ? "selected" : ""}>${ar ? "تحقق أي شرط منها (OR)" : "Match ANY filter (OR)"}</option>
          </select>
        </div>
      `,
      onMount: (body) => {
        const colSel = body.querySelector("#fltCol");
        const opSel = body.querySelector("#fltOp");
        const valInp = body.querySelector("#fltVal");
        const valWrap = body.querySelector("#fltValWrap");
        const val2Wrap = body.querySelector("#fltVal2Wrap");
        const samplesEl = body.querySelector("#fltSamples");
        const renderModalSamples = () => {
          const vals = ((meta.sample_values || {})[colSel.value] || []).slice(0, 6);
          if (!vals.length) {
            samplesEl.innerHTML = "";
            return;
          }
          samplesEl.innerHTML =
            `<span class="field-hint">${ar ? "قيم مقترحة:" : "Quick pick:"}</span>` +
            vals.map((v) => `<button type="button" class="sample-chip" data-v="${escapeHtml(v)}">${escapeHtml(v)}</button>`).join("");
          samplesEl.querySelectorAll("[data-v]").forEach((ch) => {
            ch.addEventListener("click", () => {
              valInp.value = ch.dataset.v;
              valInp.focus();
            });
          });
        };
        colSel.addEventListener("change", renderModalSamples);
        opSel.addEventListener("change", () => {
          const hideVal = opSel.value === "empty" || opSel.value === "not_empty";
          valWrap.classList.toggle("hidden", hideVal);
          val2Wrap.classList.toggle("hidden", opSel.value !== "between");
        });
        renderModalSamples();
      },
      footerButtons: [
        {
          label: ar ? "مسح الكل" : "Clear All",
          variant: "btn-ghost",
          onClick: (close) => {
            st.filters = [];
            st.page = 1;
            close();
            fetchAndRenderSheetTable();
          },
        },
        {
          label: ar ? "استخراج بشيت جديد ↗" : "Extract to New Sheet ↗",
          variant: "btn-secondary",
          onClick: async (close) => {
            const column = $("fltCol").value;
            const op = $("fltOp").value;
            const value = $("fltVal").value;
            const value2 = $("fltVal2").value;
            const logic = $("fltLogic").value;
            const combined = [...st.filters, { column, op, value, value2 }];
            close();
            try {
              const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/smart/filter-to-sheet`, {
                method: "POST",
                body: {
                  search: st.search,
                  filters: combined,
                  filter_logic: logic,
                  sort_by: st.sortBy,
                  sort_dir: st.sortDir,
                  new_sheet_name: ar ? `تصفية_${state.activeSheet}` : `Filtered_${state.activeSheet}`,
                },
              });
              state.workbook = res.workbook;
              showToast(ar ? `تم استخراج ${res.extracted_rows} سجل في شيت «${res.new_sheet_name}»!` : `Extracted ${res.extracted_rows} rows into '${res.new_sheet_name}'!`);
              openSheetPage(res.new_sheet_name, "data");
            } catch (err) {
              showToast(err.message, "error");
            }
          },
        },
        {
          label: t("apply"),
          variant: "btn-primary",
          onClick: (close) => {
            const column = $("fltCol").value;
            const op = $("fltOp").value;
            const value = $("fltVal").value;
            const value2 = $("fltVal2").value;
            st.filterLogic = $("fltLogic").value;
            st.filters.push({ column, op, value, value2 });
            st.page = 1;
            close();
            fetchAndRenderSheetTable();
          },
        },
      ],
    });
  }

  function openCleaningToolsModal() {
    const meta = getSheetMeta(state.activeSheet);
    if (!meta) return;
    const colOptions = `<option value="">${state.lang === "ar" ? "جميع الأعمدة" : "All columns"}</option>` +
      meta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    const colOnlyOptions = meta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    const dedupeColChecks = meta.columns
      .map(
        (c) => `
        <label class="check-pill">
          <input type="checkbox" class="dedupe-col-chk" value="${escapeHtml(c)}" />
          <span>${escapeHtml(c)}</span>
        </label>`
      )
      .join("");

    openModal({
      title: t("cleaningTools"),
      bodyHtml: `
        <div class="tool-section">
          <h4>${state.lang === "ar" ? "1. بحث واستبدال (Find & Replace)" : "1. Find & Replace"}</h4>
          <div class="form-grid-2">
            <input id="frFind" class="input" placeholder="${state.lang === "ar" ? "النص المراد البحث عنه" : "Find text"}" />
            <input id="frReplace" class="input" placeholder="${state.lang === "ar" ? "النص البديل" : "Replace with"}" />
          </div>
          <div class="form-grid-2">
            <select id="frCol" class="input">${colOptions}</select>
            <button id="runFindReplaceBtn" type="button" class="btn btn-primary btn-sm">${state.lang === "ar" ? "تنفيذ الاستبدال" : "Replace All"}</button>
          </div>
          <label class="col-manage-left" style="font-size:12.5px;color:var(--text-muted);cursor:pointer;">
            <input type="checkbox" id="frMatchCase" />
            <span>${escapeHtml(t("matchCaseLabel"))}</span>
          </label>
        </div>

        <div class="tool-section">
          <h4>${state.lang === "ar" ? "2. ملء الخلايا الفارغة (Fill Empty Cells)" : "2. Fill Empty Cells"}</h4>
          <div class="form-grid-2">
            <select id="fillCol" class="input">${colOnlyOptions}</select>
            <input id="fillVal" class="input" placeholder="${state.lang === "ar" ? "القيمة البديلة" : "Fill value"}" />
          </div>
          <button id="runFillEmptyBtn" type="button" class="btn btn-secondary btn-sm">${state.lang === "ar" ? "ملء الخلايا الفارغة" : "Fill Empty"}</button>
        </div>

        <div class="tool-section">
          <h4>${state.lang === "ar" ? "3. تنظيف سريع للشيت وإزالة التكرار" : "3. Quick Sheet Cleanup & Deduplicate"}</h4>
          <div class="field-hint">${escapeHtml(t("dedupeColsLabel"))}</div>
          <div class="check-pills-grid" style="max-height:110px;">${dedupeColChecks}</div>
          <div class="form-grid-2">
            <button id="runDedupeBtn" type="button" class="btn btn-secondary btn-sm">${state.lang === "ar" ? "إزالة الصفوف المكررة" : "Remove Duplicate Rows"}</button>
            <button id="runTrimBtn" type="button" class="btn btn-secondary btn-sm">${state.lang === "ar" ? "تنظيف المسافات الزائدة" : "Trim Extra Whitespace"}</button>
          </div>
        </div>
      `,
      onMount: (body, close) => {
        body.querySelector("#runFindReplaceBtn").addEventListener("click", async () => {
          const find_text = body.querySelector("#frFind").value;
          const replace_text = body.querySelector("#frReplace").value;
          const column = body.querySelector("#frCol").value || null;
          const match_case = Boolean(body.querySelector("#frMatchCase").checked);
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/tools/find-replace`, {
              method: "POST",
              body: { find_text, replace_text, column, match_case },
            });
            showToast(state.lang === "ar" ? `تم استبدال ${res.replaced_cells} خلية` : `Replaced ${res.replaced_cells} cell(s)`);
            close();
            fetchAndRenderSheetTable();
          } catch (err) {
            showToast(err.message, "error");
          }
        });

        body.querySelector("#runFillEmptyBtn").addEventListener("click", async () => {
          const column = body.querySelector("#fillCol").value;
          const fill_value = body.querySelector("#fillVal").value;
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/tools/fill-empty`, {
              method: "POST",
              body: { column, fill_value },
            });
            showToast(state.lang === "ar" ? `تم ملء ${res.filled_cells} خلية` : `Filled ${res.filled_cells} cell(s)`);
            close();
            fetchAndRenderSheetTable();
          } catch (err) {
            showToast(err.message, "error");
          }
        });

        body.querySelector("#runDedupeBtn").addEventListener("click", async () => {
          const selectedCols = Array.from(body.querySelectorAll(".dedupe-col-chk:checked")).map((c) => c.value);
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/tools/remove-duplicates`, {
              method: "POST",
              body: { columns: selectedCols.length ? selectedCols : null },
            });
            if (res.workbook) state.workbook = res.workbook;
            showToast(state.lang === "ar" ? `تم حذف ${res.removed_rows} سجل مكرر` : `Removed ${res.removed_rows} duplicate row(s)`);
            close();
            fetchAndRenderSheetTable();
          } catch (err) {
            showToast(err.message, "error");
          }
        });

        body.querySelector("#runTrimBtn").addEventListener("click", async () => {
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/tools/trim`, { method: "POST" });
            showToast(state.lang === "ar" ? `تم تنظيف ${res.cleaned_cells} خلية` : `Cleaned ${res.cleaned_cells} cell(s)`);
            close();
            fetchAndRenderSheetTable();
          } catch (err) {
            showToast(err.message, "error");
          }
        });
      },
      footerButtons: [{ label: t("close"), variant: "btn-ghost", onClick: (c) => c() }],
    });
  }

  function openManageColumnsModal() {
    const meta = getSheetMeta(state.activeSheet);
    const st = getSheetState(state.activeSheet);
    if (!meta) return;

    const colFormats = meta.column_formats || {};
    const listHtml = meta.columns
      .map((col) => {
        const visible = !st.hiddenCols.has(col);
        const fmtSpec = colFormats[col] || null;
        const effType = getEffectiveColumnType(meta, col);
        return `
          <div class="col-manage-item" data-col="${escapeHtml(col)}">
            <label class="col-manage-left">
              <input type="checkbox" class="col-vis-chk" data-col="${escapeHtml(col)}" ${visible ? "checked" : ""} />
              <span>${escapeHtml(col)}</span>
              <span class="type-tag ${fmtSpec ? "formatted" : ""}">${escapeHtml(typeBadgeSymbol(effType, fmtSpec))}</span>
            </label>
            <div style="display:flex;gap:4px;flex-wrap:wrap;">
              <button type="button" class="btn btn-secondary btn-sm col-format-btn" style="height:30px;padding:0 9px;font-size:11.5px;" data-col="${escapeHtml(col)}">${escapeHtml(t("colFormatBtn"))}</button>
              <button type="button" class="btn btn-ghost btn-sm col-rename-btn" style="height:30px;padding:0 9px;font-size:11.5px;" data-col="${escapeHtml(col)}">${state.lang === "ar" ? "تسمية" : "Rename"}</button>
              <button type="button" class="btn btn-ghost btn-sm col-del-btn" style="height:30px;padding:0 9px;font-size:11.5px;color:var(--danger);" data-col="${escapeHtml(col)}">${state.lang === "ar" ? "حذف" : "Delete"}</button>
            </div>
          </div>
        `;
      })
      .join("");

    openModal({
      title: state.lang === "ar" ? "إدارة وتنسيق وإظهار/إخفاء الأعمدة" : "Manage & Format Columns",
      wide: true,
      bodyHtml: `<div style="display:flex;flex-direction:column;gap:8px;">${listHtml}</div>`,
      onMount: (body, close) => {
        body.querySelectorAll(".col-vis-chk").forEach((chk) => {
          chk.addEventListener("change", () => {
            if (chk.checked) st.hiddenCols.delete(chk.dataset.col);
            else st.hiddenCols.add(chk.dataset.col);
            fetchAndRenderSheetTable();
          });
        });

        body.querySelectorAll(".col-format-btn").forEach((btn) => {
          btn.addEventListener("click", () => {
            const col = btn.dataset.col;
            if (window.ColumnFormatUI && typeof window.ColumnFormatUI.open === "function") {
              window.ColumnFormatUI.open(state.activeSheet, col);
            }
          });
        });

        body.querySelectorAll(".col-rename-btn").forEach((btn) => {
          btn.addEventListener("click", () => {
            const old_name = btn.dataset.col;
            openPromptModal({
              title: state.lang === "ar" ? "إعادة تسمية العمود" : "Rename Column",
              label: state.lang === "ar" ? "الاسم الجديد للعمود:" : "New column name:",
              initialValue: old_name,
              onSubmit: async (new_name) => {
                if (new_name === old_name) return;
                try {
                  const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/columns/rename`, {
                    method: "POST",
                    body: { old_name, new_name },
                  });
                  if (res.workbook) state.workbook = res.workbook;
                  if (st.sortBy === old_name) st.sortBy = new_name;
                  if (st.hiddenCols.has(old_name)) {
                    st.hiddenCols.delete(old_name);
                    st.hiddenCols.add(new_name);
                  }
                  if (Array.isArray(st.filters)) {
                    st.filters.forEach((f) => {
                      if (f.column === old_name) f.column = new_name;
                    });
                  }
                  showToast(t("savedSuccess"));
                  fetchAndRenderSheetTable();
                } catch (err) {
                  showToast(err.message, "error");
                }
              },
            });
          });
        });

        body.querySelectorAll(".col-del-btn").forEach((btn) => {
          btn.addEventListener("click", () => {
            const col = btn.dataset.col;
            openConfirmModal({
              title: state.lang === "ar" ? "حذف العمود" : "Delete Column",
              message: `${t("confirmDelete")} (${col})`,
              onConfirm: async () => {
                try {
                  const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/columns/delete`, {
                    method: "POST",
                    body: { name: col },
                  });
                  if (res.workbook) state.workbook = res.workbook;
                  st.hiddenCols.delete(col);
                  if (st.sortBy === col) {
                    st.sortBy = null;
                    st.sortDir = "asc";
                  }
                  if (Array.isArray(st.filters)) {
                    st.filters = st.filters.filter((f) => f.column !== col);
                  }
                  st.page = 1;
                  showToast(t("deletedSuccess"));
                  fetchAndRenderSheetTable();
                } catch (err) {
                  showToast(err.message, "error");
                }
              },
            });
          });
        });
      },
      footerButtons: [{ label: t("close"), variant: "btn-primary", onClick: (c) => c() }],
    });
  }

  function openCreateSheetModal() {
    openModal({
      title: t("addSheet"),
      bodyHtml: `
        <div class="form-group">
          <label>${state.lang === "ar" ? "اسم الشيت الجديد" : "New Sheet Name"}</label>
          <input id="newSheetName" class="input" placeholder="${state.lang === "ar" ? "مثال: الطلبات الجديدة" : "e.g. Orders"}" />
        </div>
        <div class="form-group">
          <label>${state.lang === "ar" ? "أسماء الأعمدة (مفصولة بفاصلة)" : "Columns (comma-separated)"}</label>
          <input id="newSheetCols" class="input" placeholder="${state.lang === "ar" ? "الاسم, التاريخ, المبلغ, الحالة" : "Name, Date, Amount, Status"}" />
        </div>
      `,
      footerButtons: [
        { label: t("cancel"), variant: "btn-ghost", onClick: (c) => c() },
        {
          label: t("save"),
          variant: "btn-primary",
          onClick: async (close) => {
            const name = $("newSheetName").value.trim();
            const cols = $("newSheetCols").value.split(/[,،]/).map((s) => s.trim()).filter(Boolean);
            if (!name) return showToast(state.lang === "ar" ? "أدخل اسم الشيت" : "Enter sheet name", "warn");
            try {
              const wb = await api("/api/sheets", { method: "POST", body: { name, columns: cols } });
              state.workbook = wb;
              close();
              showToast(t("savedSuccess"));
              openSheetPage(name);
            } catch (err) {
              showToast(err.message, "error");
            }
          },
        },
      ],
    });
  }

  // --- TAB 2: Analytics & Profiling ---

  async function loadAndRenderAnalytics() {
    const targetSheet = state.activeSheet;
    if (!targetSheet) return;
    const seq = ++requestSeq.analytics;
    const meta = getSheetMeta(targetSheet);

    try {
      const data = await api(`/api/sheet/${encodeURIComponent(targetSheet)}/analytics`);
      if (seq !== requestSeq.analytics || state.activeSheet !== targetSheet) return;
      const sheetMeta = data.sheet || meta;

      const kpiCards = [
        `<div class="kpi-card">
          <span class="kpi-label">${escapeHtml(t("totalRows"))}</span>
          <span class="kpi-value">${data.row_count.toLocaleString()}</span>
          <span class="kpi-sub">${data.col_count} ${t("colsUnit")}</span>
        </div>`,
        `<div class="kpi-card">
          <span class="kpi-label">${escapeHtml(t("completeness"))}</span>
          <span class="kpi-value">${data.completeness_pct}%</span>
          <span class="kpi-sub">${state.lang === "ar" ? "نسبة الخلايا الممتلئة" : "Non-empty cells"}</span>
        </div>`,
        ...data.kpis.slice(0, 6).map((k) => {
          const isAvgPrimary = Boolean(k.is_rate || k.agg === "avg");
          const primaryVal = isAvgPrimary ? (k.value != null ? k.value : k.avg) : (k.value != null ? k.value : k.sum);
          const primaryLabel = isAvgPrimary ? t("avgShort") : t("sumShort");
          const secondaryPart = isAvgPrimary
            ? `${t("sumShort")}: ${escapeHtml(formatMetricDisplay(k.sum, k.column, sheetMeta))}`
            : `${t("avgShort")}: ${escapeHtml(formatMetricDisplay(k.avg, k.column, sheetMeta))}`;
          return `
          <div class="kpi-card">
            <span class="kpi-label">${escapeHtml(k.column)} (${primaryLabel})</span>
            <span class="kpi-value">${escapeHtml(formatMetricDisplay(primaryVal, k.column, sheetMeta))}</span>
            <span class="kpi-sub">${secondaryPart} • ${escapeHtml(formatMetricDisplay(k.min, k.column, sheetMeta))} – ${escapeHtml(formatMetricDisplay(k.max, k.column, sheetMeta))}</span>
          </div>`;
        }),
      ];
      $("analyticsKpis").innerHTML = kpiCards.join("");

      const tbody = $("analyticsTableBody");
      tbody.innerHTML = data.profiles
        .map((p) => {
          const effType = getEffectiveColumnType(sheetMeta, p.column) || p.type || "text";
          const fmtSpec = sheetMeta && sheetMeta.column_formats ? sheetMeta.column_formats[p.column] : null;
          const topHtml = (p.top_values || [])
            .slice(0, 3)
            .map((tv) => `<span class="col-chip">${escapeHtml(formatCellDisplay(tv.value, p.column, sheetMeta))} (${tv.count})</span>`)
            .join(" ");
          return `
            <tr>
              <td><strong>${escapeHtml(p.column)}</strong></td>
              <td>
                <button type="button" class="type-tag type-tag-btn analytics-fmt-btn ${fmtSpec ? "formatted" : ""}" data-format-col="${escapeHtml(p.column)}" title="${escapeHtml(t("colFormatClickTip"))}">
                  ${escapeHtml(t(`type_${effType}`))}
                </button>
              </td>
              <td>
                <div class="progress-wrap">
                  <div class="progress-track"><div class="progress-fill" style="width:${p.completeness_pct}%"></div></div>
                  <span>${p.completeness_pct}%</span>
                </div>
              </td>
              <td class="num-cell">${p.unique_count.toLocaleString()}</td>
              <td class="num-cell">${p.sum != null ? escapeHtml(formatMetricDisplay(p.sum, p.column, sheetMeta)) : "—"}</td>
              <td class="num-cell">${p.avg != null ? escapeHtml(formatMetricDisplay(p.avg, p.column, sheetMeta)) : "—"}</td>
              <td class="num-cell">${p.median != null ? escapeHtml(formatMetricDisplay(p.median, p.column, sheetMeta)) : "—"}</td>
              <td class="num-cell">${p.min != null ? `${escapeHtml(formatMetricDisplay(p.min, p.column, sheetMeta))} / ${escapeHtml(formatMetricDisplay(p.max, p.column, sheetMeta))}` : "—"}</td>
              <td><div style="display:flex;gap:4px;flex-wrap:wrap;">${topHtml || "—"}</div></td>
            </tr>
          `;
        })
        .join("");

      tbody.querySelectorAll(".analytics-fmt-btn").forEach((btn) => {
        btn.addEventListener("click", () => {
          if (window.ColumnFormatUI && typeof window.ColumnFormatUI.open === "function") {
            window.ColumnFormatUI.open(targetSheet, btn.dataset.formatCol);
          }
        });
      });
    } catch (err) {
      if (seq !== requestSeq.analytics || state.activeSheet !== targetSheet) return;
      showToast(err.message, "error");
    }
  }

  // --- TAB 3: Pivot / Group-By ---

  function setupPivotControls() {
    const meta = getSheetMeta(state.activeSheet);
    if (!meta) return;

    const groupSel = $("pivotGroupCol");
    const valSel = $("pivotValueCol");
    const aggSel = $("pivotAggOp");

    const textCols = meta.columns.filter((c) => !isNumericType(getEffectiveColumnType(meta, c)));
    const numCols = meta.numeric_columns || [];

    groupSel.innerHTML = meta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    if (meta.recommended_group_col) groupSel.value = meta.recommended_group_col;
    else if (textCols.length) groupSel.value = textCols[0];

    valSel.innerHTML = (numCols.length ? numCols : meta.columns)
      .map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`)
      .join("");
    if (meta.recommended_value_col) valSel.value = meta.recommended_value_col;

    if (!numCols.length) {
      aggSel.value = "count";
    } else if (aggSel.value === "count") {
      aggSel.value = "sum";
    }
    valSel.disabled = aggSel.value === "count";

    runPivot();
  }

  async function runPivot() {
    const targetSheet = state.activeSheet;
    if (!targetSheet) return;
    const group_by = $("pivotGroupCol").value;
    const agg = $("pivotAggOp").value;
    const value_col = agg === "count" ? null : $("pivotValueCol").value;
    if (!group_by) return;
    const seq = ++requestSeq.pivot;
    const meta = getSheetMeta(targetSheet);

    try {
      const res = await api(`/api/sheet/${encodeURIComponent(targetSheet)}/pivot`, {
        method: "POST",
        body: { group_by, value_col, agg, limit: 20 },
      });
      if (seq !== requestSeq.pivot || state.activeSheet !== targetSheet) return;
      state.lastPivotResult = res;

      $("pivotResultTitle").innerHTML = `<bdi>${escapeHtml(group_by)}</bdi> → <bdi>${escapeHtml(agg.toUpperCase())}</bdi>${value_col ? ` (<bdi>${escapeHtml(value_col)}</bdi>)` : ""}`;
      $("pivotTableBody").innerHTML = res.items
        .map(
          (it) => `
          <tr>
            <td><strong>${escapeHtml(it.label)}</strong></td>
            <td class="num-cell">${it.row_count.toLocaleString()}</td>
            <td class="num-cell">${escapeHtml(value_col ? formatMetricDisplay(it.value, value_col, meta) : fmtNum(it.value))}</td>
            <td>
              ${
                it.share_pct != null
                  ? `<div class="progress-wrap"><div class="progress-track"><div class="progress-fill" style="width:${Math.min(it.share_pct, 100)}%"></div></div><span>${it.share_pct}%</span></div>`
                  : "—"
              }
            </td>
          </tr>
        `
        )
        .join("");

      renderPivotChart(res);
    } catch (err) {
      if (seq !== requestSeq.pivot || state.activeSheet !== targetSheet) return;
      showToast(err.message, "error");
    }
  }

  function renderPivotChart(res) {
    const meta = getSheetMeta(state.activeSheet);
    const valCol = res && res.agg !== "count" ? res.value_col : null;
    window.ExcelCharts.render($("pivotChartContainer"), {
      type: "hbar",
      items: res.items || [],
      formatValue: valCol ? (v) => formatMetricDisplay(v, valCol, meta) : undefined,
    });
  }

  function exportPivotCsv() {
    const res = state.lastPivotResult;
    if (!res || !res.items || !res.items.length) return;
    const header = [res.group_by, "Row Count", `${res.agg}(${res.value_col || "rows"})`, "Share %"];
    const lines = [
      header.join(","),
      ...res.items.map((it) => `"${String(it.label).replace(/"/g, '""')}",${it.row_count},${it.value},${it.share_pct ?? ""}`),
    ];
    const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `${state.activeSheet}_pivot.csv`;
    a.click();
  }

  // --- TAB 4: Charts Studio (All 12 Chart Types + Series Support) ---

  function syncChartStudioControlsVisibility() {
    const type = ($("chartTypeSelect") || {}).value || "bar";
    const agg = ($("chartAggSelect") || {}).value || "sum";
    const isMultiSeries = type === "stacked_bar" || type === "grouped_bar";
    const isScatter = type === "scatter";
    const isHistogram = type === "histogram";

    if ($("chartSeriesGroup")) $("chartSeriesGroup").classList.toggle("hidden", !isMultiSeries);
    if ($("chartAggGroup")) $("chartAggGroup").classList.toggle("hidden", isScatter || isHistogram);
    if ($("chartYGroup")) $("chartYGroup").classList.toggle("hidden", isHistogram);
    if ($("chartYSelect")) $("chartYSelect").disabled = !isScatter && agg === "count";

    const xLbl = $("chartXAxisLabel");
    if (xLbl) {
      if (isHistogram) {
        xLbl.textContent = state.lang === "ar" ? "العمود الرقمي (التوزيع)" : "Numeric Column";
      } else if (isScatter) {
        xLbl.textContent = state.lang === "ar" ? "المحور X (رقمي)" : "X-Axis (Numeric)";
      } else {
        xLbl.textContent = t("chartXAxis");
      }
    }
  }

  function setupChartControls() {
    const meta = getSheetMeta(state.activeSheet);
    if (!meta) return;

    const xSel = $("chartXSelect");
    const ySel = $("chartYSelect");
    const sSel = $("chartSeriesSelect");
    const aggSel = $("chartAggSelect");

    const catCols = meta.columns.filter((c) => !isNumericType(getEffectiveColumnType(meta, c)));
    const numCols = meta.numeric_columns || [];

    xSel.innerHTML = meta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    if (meta.recommended_group_col) xSel.value = meta.recommended_group_col;
    else if (catCols.length) xSel.value = catCols[0];

    ySel.innerHTML = (numCols.length ? numCols : meta.columns)
      .map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`)
      .join("");
    if (meta.recommended_value_col) ySel.value = meta.recommended_value_col;

    if (sSel) {
      const noneLabel = state.lang === "ar" ? "— بدون سلسلة —" : "— None —";
      sSel.innerHTML =
        `<option value="">${noneLabel}</option>` +
        meta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
      const secondCat = catCols.find((c) => c !== xSel.value);
      if (secondCat) sSel.value = secondCat;
    }

    if (!numCols.length) aggSel.value = "count";
    syncChartStudioControlsVisibility();
    renderStudioChart();
  }

  async function renderStudioChart() {
    const targetSheet = state.activeSheet;
    if (!targetSheet) return;
    const meta = getSheetMeta(targetSheet);
    const type = $("chartTypeSelect").value;
    let x_col = $("chartXSelect").value;
    const agg = $("chartAggSelect").value;
    let y_col = agg === "count" && type !== "scatter" ? null : $("chartYSelect").value;
    const series_col = (type === "stacked_bar" || type === "grouped_bar") && $("chartSeriesSelect")
      ? $("chartSeriesSelect").value || ""
      : "";
    if (!x_col) return;

    const numCols = (meta && meta.numeric_columns) || [];
    // Ensure scatter & histogram pick valid numeric columns smoothly
    if (type === "histogram") {
      if (numCols.length && !numCols.includes(x_col)) {
        x_col = numCols[0];
        $("chartXSelect").value = x_col;
      }
      y_col = x_col;
    } else if (type === "scatter") {
      if (numCols.length && !numCols.includes(x_col)) {
        x_col = numCols[0];
        $("chartXSelect").value = x_col;
      }
      if (!y_col || (numCols.length > 1 && y_col === x_col)) {
        const alt = numCols.find((c) => c !== x_col) || numCols[0] || x_col;
        y_col = alt;
        $("chartYSelect").value = y_col;
      }
    }

    const seq = ++requestSeq.chart;
    const formatValue = y_col && type !== "histogram" && agg !== "count"
      ? (v) => formatMetricDisplay(v, y_col, meta)
      : undefined;

    try {
      let chartPayload = null;
      try {
        const dash = await api(`/api/sheet/${encodeURIComponent(targetSheet)}/smart-dashboard`, {
          method: "POST",
          body: {
            lang: state.lang,
            chart_specs: [
              {
                id: "studio_main",
                title: "",
                type,
                x_col,
                y_col: y_col || "",
                series_col,
                agg: type === "scatter" || type === "histogram" ? "sum" : agg,
                limit: 15,
              },
            ],
          },
        });
        if (seq !== requestSeq.chart || state.activeSheet !== targetSheet) return;
        if (dash && Array.isArray(dash.charts) && dash.charts.length) {
          chartPayload = dash.charts[0];
        }
      } catch {
        // Fallback to /pivot for standard chart types if smart-dashboard fails
        const res = await api(`/api/sheet/${encodeURIComponent(targetSheet)}/pivot`, {
          method: "POST",
          body: { group_by: x_col, value_col: y_col, agg, limit: 15 },
        });
        if (seq !== requestSeq.chart || state.activeSheet !== targetSheet) return;
        chartPayload = { type, items: res.items || [], x_label: x_col, y_label: y_col || "" };
      }

      if (!chartPayload) return;

      const titleStr = type === "histogram"
        ? `${targetSheet} — ${x_col} (Histogram)`
        : type === "scatter"
          ? `${targetSheet} — ${x_col} × ${y_col || ""}`
          : `${targetSheet} — ${x_col}${series_col ? ` × ${series_col}` : ""} (${agg.toUpperCase()}${y_col ? `: ${y_col}` : ""})`;

      $("studioChartTitle").innerHTML = `<bdi>${escapeHtml(titleStr)}</bdi>`;
      state.activeStudioChart = window.ExcelCharts.render($("studioChartContainer"), {
        type: chartPayload.type || type,
        items: chartPayload.items || [],
        labels: chartPayload.labels || [],
        series: chartPayload.series || [],
        points: chartPayload.points || [],
        bins: chartPayload.bins || [],
        title: titleStr,
        xLabel: chartPayload.x_label || x_col,
        yLabel: chartPayload.y_label || y_col || "",
        formatValue,
      });
    } catch (err) {
      if (seq !== requestSeq.chart || state.activeSheet !== targetSheet) return;
      showToast(err.message, "error");
    }
  }

  // --- TAB 5: Focused Smart Tools Studio (Tool Rail + Single Active Tool Workspace) ---

  function renderSmartToolsTab() {
    const panel = $("tabSmart");
    const meta = getSheetMeta(state.activeSheet);
    if (!panel || !meta || !state.workbook) return;
    const ar = state.lang === "ar";
    const allSheets = state.workbook.sheets || [];
    const otherSheets = allSheets.filter((s) => s.name !== meta.name);
    const fallbackTarget = otherSheets[0] || meta;
    const recipesHtml = buildDemoRecipesHtml(ar);

    const toolGroups = [
      {
        title: ar ? "الربط والمقارنة بين الشيتات" : "Cross-Sheet Operations",
        items: [
          {
            id: "lookup",
            icon: "link",
            color: "emerald",
            title: ar ? "الربط الذكي" : "Smart Lookup",
            sub: ar ? "جلب أعمدة من شيت آخر" : "Pull columns via key",
            equiv: "XLOOKUP / VLOOKUP",
          },
          {
            id: "compare",
            icon: "compare",
            color: "purple",
            title: ar ? "مقارنة ومطابقة شيتين" : "Compare & Reconcile",
            sub: ar ? "كشف النواقص والفروقات Δ" : "Spot missing rows & Δ",
            equiv: "Reconciliation",
          },
          {
            id: "rollup",
            icon: "sigma",
            color: "cyan",
            title: ar ? "الملخص الشرطي" : "Conditional Rollup",
            sub: ar ? "جمع أو عدّ بشرط من شيت آخر" : "Aggregate matching rows",
            equiv: "SUMIFS / COUNTIFS",
          },
          {
            id: "append",
            icon: "layers",
            color: "amber",
            title: ar ? "دمج عدة شيتات" : "Append / Stack Sheets",
            sub: ar ? "تكديس شيتات في شيت موحد" : "Stack multiple sheets",
            equiv: "Power Query Append",
            isNew: true,
          },
        ],
      },
      {
        title: ar ? "الاستخراج والتصنيف والتنظيم" : "Extract, Tag & Transform",
        items: [
          {
            id: "filter",
            icon: "filter",
            color: "blue",
            title: ar ? "استخراج شيت مفلتر" : "Extract Filtered Sheet",
            sub: ar ? "شروط متعددة واختيار أعمدة" : "Multi-rule extract",
            equiv: "FILTER + SORT",
          },
          {
            id: "splitSheet",
            icon: "splitSheet",
            color: "emerald",
            title: ar ? "توزيع الشيت لعدة شيتات" : "Split Sheet by Category",
            sub: ar ? "شيت مستقل لكل فئة أو فرع" : "One sheet per value",
            equiv: "Auto Split Macro",
            isNew: true,
          },
          {
            id: "rules",
            icon: "rules",
            color: "rose",
            title: ar ? "التصنيف الشرطي الذكي" : "Conditional Rules",
            sub: ar ? "تسميات تلقائية بدون معادلات" : "Visual IF / IFS builder",
            equiv: "Nested IF / IFS",
            isNew: true,
          },
          {
            id: "transform",
            icon: "columns",
            color: "purple",
            title: ar ? "تقسيم ودمج الأعمدة" : "Split & Combine Columns",
            sub: ar ? "تفكيك نص أو دمج أعمدة" : "Text-to-Columns / CONCAT",
            equiv: "TEXTSPLIT / CONCAT",
          },
        ],
      },
    ];

    if (recipesHtml) {
      toolGroups.push({
        title: ar ? "اختصارات سريعة" : "Quick Scenarios",
        items: [
          {
            id: "recipes",
            icon: "zap",
            color: "amber",
            title: ar ? "سيناريوهات بضغطة زر" : "1-Click Workflows",
            sub: ar ? "تجربة جاهزة لملف الأعمال" : "Demo enterprise recipes",
            equiv: "1-Click",
          },
        ],
      });
    }

    const validIds = toolGroups.flatMap((g) => g.items.map((it) => it.id));
    if (!validIds.includes(state.activeSmartTool)) {
      state.activeSmartTool = "lookup";
    }

    const railHtml = toolGroups
      .map(
        (grp) => `
        <div class="smart-rail-group">
          <div class="smart-rail-group-title">${escapeHtml(grp.title)}</div>
          ${grp.items
            .map(
              (item) => `
              <button type="button" class="smart-rail-btn ${state.activeSmartTool === item.id ? "active" : ""}" data-smart-tool="${item.id}">
                <span class="smart-rail-icon ${item.color}">${svgIcon(item.icon, 17)}</span>
                <span class="smart-rail-text">
                  <span class="smart-rail-title-row">
                    <span class="smart-rail-title">${escapeHtml(item.title)}</span>
                    ${item.isNew ? `<span class="new-badge">${ar ? "جديد" : "NEW"}</span>` : ""}
                  </span>
                  <span class="smart-rail-sub">${escapeHtml(item.sub)}</span>
                </span>
              </button>
            `
            )
            .join("")}
        </div>
      `
      )
      .join("");

    panel.innerHTML = `
      <div class="smart-studio">
        <aside class="smart-rail" role="tablist" aria-label="${ar ? "أدوات الربط الذكية" : "Smart Tools"}">
          ${railHtml}
        </aside>
        <div id="smartToolWorkspace" class="smart-workspace"></div>
      </div>
    `;

    panel.querySelectorAll("[data-smart-tool]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.activeSmartTool = btn.dataset.smartTool;
        panel.querySelectorAll("[data-smart-tool]").forEach((b) => b.classList.toggle("active", b === btn));
        mountActiveSmartTool();
      });
    });

    const srcColsOpts = meta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    const targetSheetOpts = (otherSheets.length ? otherSheets : allSheets)
      .map((s) => `<option value="${escapeHtml(s.name)}">${escapeHtml(s.name)} (${s.row_count})</option>`)
      .join("");

    function sampleChipsHtml(sheetMeta, colName, clickable = false) {
      const samples = ((sheetMeta && sheetMeta.sample_values) || {})[colName] || [];
      if (!samples.length) return `<span class="field-hint">${ar ? "لا توجد قيم عينة" : "No sample values"}</span>`;
      const shown = samples.slice(0, clickable ? 6 : 4);
      const labelPrefix = clickable
        ? `<span class="field-hint">${ar ? "قيم مقترحة:" : "Quick pick:"}</span>`
        : `<span class="field-hint">${ar ? "أمثلة:" : "Samples:"}</span>`;
      return (
        labelPrefix +
        shown
          .map((v) =>
            clickable
              ? `<button type="button" class="sample-chip" data-pick-val="${escapeHtml(v)}">${escapeHtml(v)}</button>`
              : `<span class="sample-chip static">${escapeHtml(v)}</span>`
          )
          .join("")
      );
    }

    function filterOpOptionsHtml() {
      return `
        <option value="equals">${ar ? "يساوي (=)" : "Equals (=)"}</option>
        <option value="not_equals">${ar ? "لا يساوي (≠)" : "Not equals (≠)"}</option>
        <option value="contains">${ar ? "يحتوي على" : "Contains"}</option>
        <option value="not_contains">${ar ? "لا يحتوي على" : "Does not contain"}</option>
        <option value="in_list">${ar ? "ضمن قائمة (A, B)" : "In list (A, B)"}</option>
        <option value="gte">${ar ? "أكبر أو يساوي (≥)" : "Greater or equal (≥)"}</option>
        <option value="gt">${ar ? "أكبر من (>)" : "Greater than (>)"}</option>
        <option value="lte">${ar ? "أصغر أو يساوي (≤)" : "Less or equal (≤)"}</option>
        <option value="lt">${ar ? "أصغر من (<)" : "Less than (<)"}</option>
        <option value="between">${ar ? "بين قيمتين" : "Between"}</option>
        <option value="not_empty">${ar ? "غير فارغ" : "Not empty"}</option>
        <option value="empty">${ar ? "فارغ" : "Is empty"}</option>
      `;
    }

    function wireSegmented(container, selector, onChange) {
      const wrap = container.querySelector(selector);
      if (!wrap) return;
      wrap.querySelectorAll(".segmented-btn").forEach((b) => {
        b.addEventListener("click", () => {
          wrap.querySelectorAll(".segmented-btn").forEach((x) => x.classList.toggle("active", x === b));
          if (onChange) onChange(b.dataset.val);
        });
      });
    }

    function getSegmentedVal(container, selector, fallback = "") {
      const active = container.querySelector(`${selector} .segmented-btn.active`);
      return active ? active.dataset.val : fallback;
    }

    function mountActiveSmartTool() {
      const ws = $("smartToolWorkspace");
      if (!ws) return;
      const toolId = state.activeSmartTool;

      // =====================================================
      // 1) SMART LOOKUP (Visual XLOOKUP / VLOOKUP)
      // =====================================================
      if (toolId === "lookup") {
        ws.innerHTML = `
          <div class="smart-ws-header">
            <div class="smart-ws-title-group">
              <div class="feature-icon emerald" style="margin:0;flex-shrink:0;">${svgIcon("link", 20)}</div>
              <div>
                <h3>${ar ? "الربط الذكي بين الشيتات" : "Smart Cross-Sheet Lookup"}</h3>
                <p>${ar ? "اربط هذا الشيت بشيت مرجعي آخر واجلب أي عدد من الأعمدة فوراً بدون معادلات أو أخطاء #N/A." : "Match this sheet with another sheet by key and pull multiple columns instantly with zero formulas."}</p>
              </div>
            </div>
            <span class="excel-equiv-pill">XLOOKUP / VLOOKUP</span>
          </div>

          <div class="smart-ws-body">
            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">1</span>${ar ? "اختر الشيت المرجعي ومفاتيح المطابقة" : "Choose Reference Sheet & Match Keys"}</span>
              </div>
              <div class="form-group">
                <label>${ar ? "الشيت المرجعي للبحث فيه" : "Lookup Target Sheet"}</label>
                <select id="slTargetSheet" class="input">${targetSheetOpts}</select>
              </div>
              <div class="key-bridge-grid">
                <div class="form-group">
                  <label>${ar ? `عمود المفتاح هنا (${escapeHtml(meta.name)})` : `Source Key (${escapeHtml(meta.name)})`}</label>
                  <select id="slSourceKey" class="input">${srcColsOpts}</select>
                  <div id="slSourceSamples" class="sample-chips"></div>
                </div>
                <div class="key-bridge-arrow" aria-hidden="true">${svgIcon("bridge", 16)}</div>
                <div class="form-group">
                  <label>${ar ? "عمود المفتاح المطابق في المرجع" : "Target Match Key"}</label>
                  <select id="slTargetKey" class="input"></select>
                  <div id="slTargetSamples" class="sample-chips"></div>
                </div>
              </div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">2</span>${ar ? "حدد الأعمدة المراد جلبها وخيارات التطابق" : "Select Columns to Pull & Match Options"}</span>
              </div>
              <div class="check-pills-wrap">
                <div class="check-pills-bar">
                  <span class="muted-text">${ar ? "الأعمدة المتاحة في الشيت المرجعي" : "Available columns"} <span id="slPickedCount" class="count-pill">0</span></span>
                  <div class="check-pills-actions">
                    <button type="button" id="slSelectAllCols" class="mini-link-btn">${ar ? "تحديد الكل" : "Select All"}</button>
                    <button type="button" id="slClearAllCols" class="mini-link-btn">${ar ? "مسح" : "Clear"}</button>
                  </div>
                </div>
                <div id="slPullColsBox" class="check-pills-grid"></div>
              </div>

              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "عند عدم وجود تطابق اكتب:" : "If Not Found (Fallback):"}</label>
                  <input id="slFallback" class="input" value="${ar ? "غير موجود" : "Not Found"}" />
                </div>
                <div class="form-group">
                  <label>${ar ? "عند تكرار المفتاح في المرجع" : "Duplicate Key Strategy"}</label>
                  <div id="slStrategySeg" class="segmented-control">
                    <button type="button" class="segmented-btn active" data-val="first">${ar ? "أول مطابقة" : "First Match"}</button>
                    <button type="button" class="segmented-btn" data-val="last">${ar ? "آخر مطابقة" : "Last Match"}</button>
                  </div>
                </div>
              </div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">3</span>${ar ? "مكان حفظ النتيجة" : "Output Destination"}</span>
              </div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "طريقة الإخراج" : "Output Mode"}</label>
                  <div id="slModeSeg" class="segmented-control">
                    <button type="button" class="segmented-btn active" data-val="new_sheet">${ar ? "شيت جديد مدمج" : "New Merged Sheet"}</button>
                    <button type="button" class="segmented-btn" data-val="in_place">${ar ? "إضافة هنا" : "Add In-Place"}</button>
                  </div>
                </div>
                <div class="form-group" id="slNewNameWrap">
                  <label>${ar ? "اسم الشيت الجديد" : "New Sheet Name"}</label>
                  <input id="slNewName" class="input" />
                </div>
              </div>
            </div>
          </div>

          <div class="smart-ws-footer">
            <span class="smart-ws-footer-note">${svgIcon("check", 15)} ${ar ? "يدعم التراجع Undo أو إنشاء شيت مستقل دون المساس بالأصل" : "Safe non-destructive output or undoable in-place update"}</span>
            <button type="button" id="runSmartLookupBtn" class="btn btn-primary">
              ${svgIcon("link", 16)}
              <span>${ar ? "تنفيذ الربط الذكي الآن" : "Run Smart Lookup"}</span>
            </button>
          </div>
        `;

        wireSegmented(ws, "#slStrategySeg");
        wireSegmented(ws, "#slModeSeg", (val) => {
          ws.querySelector("#slNewNameWrap").classList.toggle("hidden", val !== "new_sheet");
        });

        function updateLookupPickedCount() {
          const cnt = ws.querySelectorAll(".sl-pull-chk:checked").length;
          ws.querySelector("#slPickedCount").textContent = String(cnt);
        }

        function renderPullPills(tgtMeta, chosenKey) {
          ws.querySelector("#slPullColsBox").innerHTML =
            tgtMeta.columns
              .filter((c) => c !== chosenKey)
              .map(
                (c, idx) => `
                <label class="check-pill">
                  <input type="checkbox" class="sl-pull-chk" value="${escapeHtml(c)}" ${idx < 3 ? "checked" : ""} />
                  <span>${escapeHtml(c)}</span>
                </label>`
              )
              .join("") || `<span class="muted-text">—</span>`;
          ws.querySelectorAll(".sl-pull-chk").forEach((el) => el.addEventListener("change", updateLookupPickedCount));
          updateLookupPickedCount();
        }

        function syncLookupCols(autoDetectShared = true) {
          const tgtMeta = getSheetMeta(ws.querySelector("#slTargetSheet").value) || fallbackTarget;
          const srcKeyEl = ws.querySelector("#slSourceKey");
          const tgtKeyEl = ws.querySelector("#slTargetKey");
          tgtKeyEl.innerHTML = tgtMeta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
          if (tgtMeta.columns.includes(srcKeyEl.value)) {
            tgtKeyEl.value = srcKeyEl.value;
          } else if (autoDetectShared) {
            const shared = tgtMeta.columns.find((c) => meta.columns.includes(c));
            if (shared) {
              srcKeyEl.value = shared;
              tgtKeyEl.value = shared;
            }
          }
          ws.querySelector("#slSourceSamples").innerHTML = sampleChipsHtml(meta, srcKeyEl.value, false);
          ws.querySelector("#slTargetSamples").innerHTML = sampleChipsHtml(tgtMeta, tgtKeyEl.value, false);
          renderPullPills(tgtMeta, tgtKeyEl.value);
          ws.querySelector("#slNewName").value = `${meta.name} + ${tgtMeta.name}`.slice(0, 28);
        }

        ws.querySelector("#slTargetSheet").addEventListener("change", () => syncLookupCols(true));
        ws.querySelector("#slSourceKey").addEventListener("change", () => syncLookupCols(false));
        ws.querySelector("#slTargetKey").addEventListener("change", () => {
          const tgtMeta = getSheetMeta(ws.querySelector("#slTargetSheet").value) || fallbackTarget;
          ws.querySelector("#slTargetSamples").innerHTML = sampleChipsHtml(tgtMeta, ws.querySelector("#slTargetKey").value, false);
          renderPullPills(tgtMeta, ws.querySelector("#slTargetKey").value);
        });
        ws.querySelector("#slSelectAllCols").addEventListener("click", () => {
          ws.querySelectorAll(".sl-pull-chk").forEach((c) => (c.checked = true));
          updateLookupPickedCount();
        });
        ws.querySelector("#slClearAllCols").addEventListener("click", () => {
          ws.querySelectorAll(".sl-pull-chk").forEach((c) => (c.checked = false));
          updateLookupPickedCount();
        });
        syncLookupCols(true);

        if (state.pendingSmartPrefill && state.pendingSmartPrefill.tool === "lookup") {
          const pf = state.pendingSmartPrefill;
          state.pendingSmartPrefill = null;
          if (pf.target_sheet) {
            const tgtSel = ws.querySelector("#slTargetSheet");
            if (Array.from(tgtSel.options).some((o) => o.value === pf.target_sheet)) {
              tgtSel.value = pf.target_sheet;
              syncLookupCols(false);
            }
          }
          if (pf.source_key) ws.querySelector("#slSourceKey").value = pf.source_key;
          if (pf.target_key) ws.querySelector("#slTargetKey").value = pf.target_key;
          const tgtMeta = getSheetMeta(ws.querySelector("#slTargetSheet").value) || fallbackTarget;
          ws.querySelector("#slSourceSamples").innerHTML = sampleChipsHtml(meta, ws.querySelector("#slSourceKey").value, false);
          ws.querySelector("#slTargetSamples").innerHTML = sampleChipsHtml(tgtMeta, ws.querySelector("#slTargetKey").value, false);
          renderPullPills(tgtMeta, ws.querySelector("#slTargetKey").value);
        }

        ws.querySelector("#runSmartLookupBtn").addEventListener("click", async () => {
          const pull_columns = Array.from(ws.querySelectorAll(".sl-pull-chk:checked")).map((el) => el.value);
          if (!pull_columns.length) {
            return showToast(ar ? "اختر عموداً واحداً على الأقل لجلبه" : "Select at least one column to pull", "warn");
          }
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/lookup`, {
              method: "POST",
              body: {
                source_key: ws.querySelector("#slSourceKey").value,
                target_sheet: ws.querySelector("#slTargetSheet").value,
                target_key: ws.querySelector("#slTargetKey").value,
                pull_columns,
                not_found_value: ws.querySelector("#slFallback").value,
                mode: getSegmentedVal(ws, "#slModeSeg", "new_sheet"),
                new_sheet_name: ws.querySelector("#slNewName").value.trim() || null,
                match_strategy: getSegmentedVal(ws, "#slStrategySeg", "first"),
              },
            });
            state.workbook = res.workbook;
            showToast(
              ar
                ? `تمت مطابقة ${res.matched_rows} من أصل ${res.total_rows} سجل بنجاح!`
                : `Matched ${res.matched_rows} of ${res.total_rows} rows!`
            );
            openSheetPage(res.target_sheet_name, "data");
          } catch (err) {
            showToast(err.message, "error");
          }
        });
        return;
      }

      // =====================================================
      // 2) COMPARE & RECONCILE TWO SHEETS
      // =====================================================
      if (toolId === "compare") {
        ws.innerHTML = `
          <div class="smart-ws-header">
            <div class="smart-ws-title-group">
              <div class="feature-icon purple" style="margin:0;flex-shrink:0;">${svgIcon("compare", 20)}</div>
              <div>
                <h3>${ar ? "مقارنة شيتين وكشف الفروقات (مطابقة الحسابات)" : "Compare Two Sheets & Find Discrepancies"}</h3>
                <p>${ar ? "قارن هذا الشيت مع أي شيت آخر لكشف السجلات المفقودة واختلافات المبالغ (Δ) تلقائياً في تقرير مطابقة جاهز." : "Reconcile this sheet against another to spot missing records and exact numeric differences (Δ)."}</p>
              </div>
            </div>
            <span class="excel-equiv-pill">Reconcile / Diff</span>
          </div>

          <div class="smart-ws-body">
            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">1</span>${ar ? `الطرف الأول (${escapeHtml(meta.name)})` : `First Sheet (${escapeHtml(meta.name)})`}</span>
              </div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "عمود المفتاح (رقم الفاتورة / الرمز)" : "Key Column"}</label>
                  <select id="scKeyA" class="input">${srcColsOpts}</select>
                  <div id="scKeyASamples" class="sample-chips"></div>
                </div>
                <div class="form-group">
                  <label>${ar ? "عمود القيمة للمقارنة (اختياري)" : "Value Column (optional)"}</label>
                  <select id="scValA" class="input">
                    <option value="">${ar ? "مقارنة وجود المفتاح فقط" : "Key presence only"}</option>
                    ${srcColsOpts}
                  </select>
                </div>
              </div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">2</span>${ar ? "الطرف الثاني للمقارنة معه" : "Second Sheet (Sheet B)"}</span>
              </div>
              <div class="form-grid-3">
                <div class="form-group">
                  <label>${ar ? "اختر الشيت الثاني" : "Second Sheet"}</label>
                  <select id="scSheetB" class="input">${targetSheetOpts}</select>
                </div>
                <div class="form-group">
                  <label>${ar ? "عمود المفتاح في الشيت الثاني" : "Key in Sheet B"}</label>
                  <select id="scKeyB" class="input"></select>
                  <div id="scKeyBSamples" class="sample-chips"></div>
                </div>
                <div class="form-group">
                  <label>${ar ? "عمود القيمة في الشيت الثاني" : "Value in Sheet B"}</label>
                  <select id="scValB" class="input"></select>
                </div>
              </div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">3</span>${ar ? "خيارات المطابقة والتقرير" : "Reconciliation Options"}</span>
              </div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "هامش السماح للفرق الرقمي (Tolerance)" : "Numeric Tolerance (ignore rounding ≤)"}</label>
                  <input id="scTolerance" type="number" step="any" min="0" class="input" value="0" placeholder="0" />
                  <span class="field-hint">${ar ? "مثال: اكتب 0.5 لتجاهل فروقات التقريب البسيطة" : "e.g. 0.5 to ignore minor rounding differences"}</span>
                </div>
                <div class="form-group">
                  <label>${ar ? "اسم شيت التقرير الجديد" : "Output Report Sheet Name"}</label>
                  <input id="scOutName" class="input" />
                </div>
              </div>
              <label class="toggle-row">
                <span class="toggle-row-text">
                  <span class="toggle-row-title">${ar ? "إظهار الفروقات والنواقص فقط" : "Show differences & missing records only"}</span>
                  <span class="toggle-row-sub">${ar ? "يخفي السجلات المتطابقة 100% لتركيز التدقيق على الأخطاء" : "Hides exact matches so you focus only on discrepancies"}</span>
                </span>
                <span class="toggle-switch">
                  <input type="checkbox" id="scOnlyDiff" checked />
                  <span class="toggle-slider"></span>
                </span>
              </label>
            </div>
          </div>

          <div class="smart-ws-footer">
            <span class="smart-ws-footer-note">${svgIcon("check", 15)} ${ar ? "يولّد شيت مطابقة مستقل مع عمود حالة ملون وعمود الفرق (Δ)" : "Generates a dedicated reconciliation sheet with status & delta (Δ)"}</span>
            <button type="button" id="runCompareSheetsBtn" class="btn btn-primary">
              ${svgIcon("compare", 16)}
              <span>${ar ? "توليد شيت المطابقة والفروقات" : "Generate Reconciliation Sheet"}</span>
            </button>
          </div>
        `;

        if (meta.recommended_value_col) ws.querySelector("#scValA").value = meta.recommended_value_col;
        const bankSheet = otherSheets.find((s) => s.name.includes("البنك") || s.name.toLowerCase().includes("bank"));
        if (bankSheet) ws.querySelector("#scSheetB").value = bankSheet.name;

        function syncCompareCols() {
          const sb = getSheetMeta(ws.querySelector("#scSheetB").value) || fallbackTarget;
          const keyA = ws.querySelector("#scKeyA").value;
          ws.querySelector("#scKeyASamples").innerHTML = sampleChipsHtml(meta, keyA, false);
          ws.querySelector("#scKeyB").innerHTML = sb.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
          if (sb.columns.includes(keyA)) ws.querySelector("#scKeyB").value = keyA;
          ws.querySelector("#scKeyBSamples").innerHTML = sampleChipsHtml(sb, ws.querySelector("#scKeyB").value, false);
          ws.querySelector("#scValB").innerHTML =
            `<option value="">${ar ? "بدون مقارنة قيمة" : "None"}</option>` +
            sb.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
          if (sb.recommended_value_col) ws.querySelector("#scValB").value = sb.recommended_value_col;
          ws.querySelector("#scOutName").value = (ar ? `مطابقة_${meta.name}_${sb.name}` : `Compare_${meta.name}_${sb.name}`).slice(0, 28);
        }
        ws.querySelector("#scSheetB").addEventListener("change", syncCompareCols);
        ws.querySelector("#scKeyA").addEventListener("change", syncCompareCols);
        ws.querySelector("#scKeyB").addEventListener("change", () => {
          const sb = getSheetMeta(ws.querySelector("#scSheetB").value) || fallbackTarget;
          ws.querySelector("#scKeyBSamples").innerHTML = sampleChipsHtml(sb, ws.querySelector("#scKeyB").value, false);
        });
        syncCompareCols();

        if (state.pendingSmartPrefill && state.pendingSmartPrefill.tool === "compare") {
          const pf = state.pendingSmartPrefill;
          state.pendingSmartPrefill = null;
          if (pf.sheet_b) {
            const bSel = ws.querySelector("#scSheetB");
            if (Array.from(bSel.options).some((o) => o.value === pf.sheet_b)) {
              bSel.value = pf.sheet_b;
            }
          }
          if (pf.key_a) ws.querySelector("#scKeyA").value = pf.key_a;
          syncCompareCols();
          if (pf.key_b) {
            ws.querySelector("#scKeyB").value = pf.key_b;
            const sb = getSheetMeta(ws.querySelector("#scSheetB").value) || fallbackTarget;
            ws.querySelector("#scKeyBSamples").innerHTML = sampleChipsHtml(sb, pf.key_b, false);
          }
        }

        ws.querySelector("#runCompareSheetsBtn").addEventListener("click", async () => {
          try {
            const res = await api("/api/smart/compare-sheets", {
              method: "POST",
              body: {
                sheet_a: meta.name,
                key_a: ws.querySelector("#scKeyA").value,
                val_a: ws.querySelector("#scValA").value || null,
                sheet_b: ws.querySelector("#scSheetB").value,
                key_b: ws.querySelector("#scKeyB").value,
                val_b: ws.querySelector("#scValB").value || null,
                only_differences: ws.querySelector("#scOnlyDiff").checked,
                tolerance: Number(ws.querySelector("#scTolerance").value) || 0,
                new_sheet_name: ws.querySelector("#scOutName").value.trim() || null,
              },
            });
            state.workbook = res.workbook;
            showToast(
              ar
                ? `المطابقة اكتملت: ${res.exact_matches} متطابق، ${res.mismatches} اختلاف قيمة، ${res.only_in_a + res.only_in_b} مفقود.`
                : `Compared: ${res.exact_matches} matched, ${res.mismatches} mismatches, ${res.only_in_a + res.only_in_b} missing.`
            );
            openSheetPage(res.new_sheet_name, "data");
          } catch (err) {
            showToast(err.message, "error");
          }
        });
        return;
      }

      // =====================================================
      // 3) CONDITIONAL ROLLUP (SUMIFS / COUNTIFS / AVERAGEIFS)
      // =====================================================
      if (toolId === "rollup") {
        ws.innerHTML = `
          <div class="smart-ws-header">
            <div class="smart-ws-title-group">
              <div class="feature-icon cyan" style="margin:0;flex-shrink:0;">${svgIcon("sigma", 20)}</div>
              <div>
                <h3>${ar ? "الملخص الشرطي عبر الشيتات" : "Cross-Sheet Conditional Rollup"}</h3>
                <p>${ar ? "احسب مجموع أو عدد أو متوسط السجلات المرتبطة من شيت التفاصيل (مع شرط اختياري مثل المدفوعة فقط) بدون كتابة SUMIFS." : "Sum, Count, or Average matching records from a detail sheet — with an optional filter condition — zero SUMIFS formulas."}</p>
              </div>
            </div>
            <span class="excel-equiv-pill">SUMIFS / COUNTIFS</span>
          </div>

          <div class="smart-ws-body">
            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">1</span>${ar ? "ربط الشيت الحالي بشيت التفاصيل" : "Link Current Sheet to Detail Sheet"}</span>
              </div>
              <div class="form-group">
                <label>${ar ? "شيت التفاصيل للجمع منه" : "Detail Sheet to Aggregate"}</label>
                <select id="srDetailSheet" class="input">${targetSheetOpts}</select>
              </div>
              <div class="key-bridge-grid">
                <div class="form-group">
                  <label>${ar ? `المفتاح هنا (${escapeHtml(meta.name)})` : `Key in (${escapeHtml(meta.name)})`}</label>
                  <select id="srSourceKey" class="input">${srcColsOpts}</select>
                  <div id="srSrcSamples" class="sample-chips"></div>
                </div>
                <div class="key-bridge-arrow" aria-hidden="true">${svgIcon("bridge", 16)}</div>
                <div class="form-group">
                  <label>${ar ? "المفتاح المطابق في شيت التفاصيل" : "Matching Key in Detail Sheet"}</label>
                  <select id="srDetailKey" class="input"></select>
                  <div id="srDetSamples" class="sample-chips"></div>
                </div>
              </div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">2</span>${ar ? "العملية الحسابية وشرط التصفية (اختياري)" : "Aggregation & Optional Condition"}</span>
              </div>
              <div class="form-grid-3">
                <div class="form-group">
                  <label>${ar ? "العملية الحسابية" : "Operation"}</label>
                  <select id="srAgg" class="input">
                    <option value="sum">${ar ? "المجموع (SUMIFS)" : "Sum (SUMIFS)"}</option>
                    <option value="count">${ar ? "العدد (COUNTIFS)" : "Count (COUNTIFS)"}</option>
                    <option value="avg">${ar ? "المتوسط (AVERAGEIFS)" : "Average (AVERAGEIFS)"}</option>
                    <option value="max">${ar ? "الأعلى (MAXIFS)" : "Max (MAXIFS)"}</option>
                    <option value="min">${ar ? "الأدنى (MINIFS)" : "Min (MINIFS)"}</option>
                  </select>
                </div>
                <div class="form-group">
                  <label>${ar ? "عمود القيمة الرقمية" : "Numeric Column"}</label>
                  <select id="srValCol" class="input"></select>
                </div>
                <div class="form-group">
                  <label>${ar ? "اسم العمود الناتج" : "Result Column Name"}</label>
                  <input id="srOutCol" class="input" placeholder="${ar ? "مثال: إجمالي الطلبات" : "e.g. Total Orders"}" />
                </div>
              </div>

              <label class="toggle-row">
                <span class="toggle-row-text">
                  <span class="toggle-row-title">${ar ? "تطبيق شرط تصفية قبل الجمع (مثل الحالة = مدفوعة)" : "Apply filter condition before aggregating"}</span>
                  <span class="toggle-row-sub">${ar ? "يحسب فقط السجلات التي تحقق الشرط من شيت التفاصيل" : "Only aggregates detail rows matching your condition"}</span>
                </span>
                <span class="toggle-switch">
                  <input type="checkbox" id="srUseCond" />
                  <span class="toggle-slider"></span>
                </span>
              </label>

              <div id="srCondBox" class="form-grid-3 hidden">
                <div class="form-group">
                  <label>${ar ? "عمود الشرط في التفاصيل" : "Condition Column"}</label>
                  <select id="srCondCol" class="input"></select>
                </div>
                <div class="form-group">
                  <label>${ar ? "الشرط" : "Operator"}</label>
                  <select id="srCondOp" class="input">${filterOpOptionsHtml()}</select>
                </div>
                <div class="form-group">
                  <label>${ar ? "القيمة المطلوبة" : "Condition Value"}</label>
                  <input id="srCondVal" class="input" placeholder="${ar ? "مثال: مدفوعة" : "e.g. Paid"}" />
                  <div id="srCondSamples" class="sample-chips"></div>
                </div>
              </div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">3</span>${ar ? "مكان وضع النتيجة" : "Output Destination"}</span>
              </div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "طريقة الإخراج" : "Output Mode"}</label>
                  <div id="srModeSeg" class="segmented-control">
                    <button type="button" class="segmented-btn active" data-val="new_sheet">${ar ? "شيت ملخص جديد" : "New Summary Sheet"}</button>
                    <button type="button" class="segmented-btn" data-val="in_place">${ar ? "إضافة كعمود هنا" : "Add Column Here"}</button>
                  </div>
                </div>
                <div class="form-group" id="srNewSheetWrap">
                  <label>${ar ? "اسم الشيت الجديد" : "New Sheet Name"}</label>
                  <input id="srNewSheetName" class="input" value="${escapeHtml(ar ? `ملخص_${meta.name}` : `Rollup_${meta.name}`)}" />
                </div>
              </div>
            </div>
          </div>

          <div class="smart-ws-footer">
            <span class="smart-ws-footer-note">${svgIcon("check", 15)} ${ar ? "يحسب كل صف بدقة ويعطي 0 عند عدم وجود سجلات مطابقة" : "Computes exact rollup per row and defaults to 0 when unmatched"}</span>
            <button type="button" id="runRollupBtn" class="btn btn-primary">
              ${svgIcon("sigma", 16)}
              <span>${ar ? "حساب وتوليد الملخص الآن" : "Compute Rollup Now"}</span>
            </button>
          </div>
        `;

        wireSegmented(ws, "#srModeSeg", (val) => {
          ws.querySelector("#srNewSheetWrap").classList.toggle("hidden", val !== "new_sheet");
        });

        function updateRollupCondSamples() {
          const det = getSheetMeta(ws.querySelector("#srDetailSheet").value) || fallbackTarget;
          const col = ws.querySelector("#srCondCol").value;
          const box = ws.querySelector("#srCondSamples");
          box.innerHTML = sampleChipsHtml(det, col, true);
          box.querySelectorAll("[data-pick-val]").forEach((chip) => {
            chip.addEventListener("click", () => {
              ws.querySelector("#srCondVal").value = chip.dataset.pickVal;
            });
          });
        }

        function syncRollupCols() {
          const det = getSheetMeta(ws.querySelector("#srDetailSheet").value) || fallbackTarget;
          ws.querySelector("#srDetailKey").innerHTML = det.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
          ws.querySelector("#srCondCol").innerHTML = det.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
          const shared = det.columns.find((c) => meta.columns.includes(c));
          if (shared) {
            ws.querySelector("#srSourceKey").value = shared;
            ws.querySelector("#srDetailKey").value = shared;
          }
          const numCols = det.numeric_columns.length ? det.numeric_columns : det.columns;
          ws.querySelector("#srValCol").innerHTML = numCols.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
          if (det.recommended_value_col) ws.querySelector("#srValCol").value = det.recommended_value_col;
          ws.querySelector("#srValCol").disabled = ws.querySelector("#srAgg").value === "count";
          ws.querySelector("#srSrcSamples").innerHTML = sampleChipsHtml(meta, ws.querySelector("#srSourceKey").value, false);
          ws.querySelector("#srDetSamples").innerHTML = sampleChipsHtml(det, ws.querySelector("#srDetailKey").value, false);
          updateRollupCondSamples();
        }

        ws.querySelector("#srDetailSheet").addEventListener("change", syncRollupCols);
        ws.querySelector("#srSourceKey").addEventListener("change", () => {
          ws.querySelector("#srSrcSamples").innerHTML = sampleChipsHtml(meta, ws.querySelector("#srSourceKey").value, false);
        });
        ws.querySelector("#srDetailKey").addEventListener("change", () => {
          const det = getSheetMeta(ws.querySelector("#srDetailSheet").value) || fallbackTarget;
          ws.querySelector("#srDetSamples").innerHTML = sampleChipsHtml(det, ws.querySelector("#srDetailKey").value, false);
        });
        ws.querySelector("#srCondCol").addEventListener("change", updateRollupCondSamples);
        ws.querySelector("#srAgg").addEventListener("change", () => {
          ws.querySelector("#srValCol").disabled = ws.querySelector("#srAgg").value === "count";
        });
        ws.querySelector("#srUseCond").addEventListener("change", (e) => {
          ws.querySelector("#srCondBox").classList.toggle("hidden", !e.target.checked);
        });
        syncRollupCols();

        ws.querySelector("#runRollupBtn").addEventListener("click", async () => {
          const useCond = ws.querySelector("#srUseCond").checked;
          const mode = getSegmentedVal(ws, "#srModeSeg", "new_sheet");
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/rollup`, {
              method: "POST",
              body: {
                source_key: ws.querySelector("#srSourceKey").value,
                detail_sheet: ws.querySelector("#srDetailSheet").value,
                detail_key: ws.querySelector("#srDetailKey").value,
                agg: ws.querySelector("#srAgg").value,
                value_col: ws.querySelector("#srAgg").value === "count" ? null : ws.querySelector("#srValCol").value,
                condition_col: useCond ? ws.querySelector("#srCondCol").value : null,
                condition_op: useCond ? ws.querySelector("#srCondOp").value : "equals",
                condition_val: useCond ? ws.querySelector("#srCondVal").value : "",
                result_col_name: ws.querySelector("#srOutCol").value.trim() || null,
                mode,
                new_sheet_name: mode === "new_sheet" ? ws.querySelector("#srNewSheetName").value.trim() || null : null,
              },
            });
            state.workbook = res.workbook;
            showToast(ar ? `تم حساب «${res.result_column}» بنجاح!` : `Computed '${res.result_column}'!`);
            openSheetPage(res.target_sheet_name, "data");
          } catch (err) {
            showToast(err.message, "error");
          }
        });
        return;
      }

      // =====================================================
      // 4) NEW: APPEND / STACK MULTIPLE SHEETS (Power Query Append)
      // =====================================================
      if (toolId === "append") {
        const sheetPills = allSheets
          .map(
            (s, i) => `
            <label class="check-pill">
              <input type="checkbox" class="ap-sheet-chk" value="${escapeHtml(s.name)}" data-rows="${s.row_count}" ${i < 2 ? "checked" : ""} />
              <span>${escapeHtml(s.name)}</span>
              <span class="muted-text" style="font-size:11px;">(${s.row_count})</span>
            </label>`
          )
          .join("");

        ws.innerHTML = `
          <div class="smart-ws-header">
            <div class="smart-ws-title-group">
              <div class="feature-icon amber" style="margin:0;flex-shrink:0;">${svgIcon("layers", 20)}</div>
              <div>
                <h3>${ar ? "دمج وتكديس عدة شيتات في شيت واحد" : "Append / Stack Multiple Sheets"}</h3>
                <p>${ar ? "اجمع شيتات الأشهر أو الفروع عمودياً في شيت رئيسي موحد مع توحيد الأعمدة وإضافة عمود يوضح مصدر كل سجل." : "Stack monthly or branch sheets vertically into one master table with automatic column alignment and source tagging."}</p>
              </div>
            </div>
            <span class="excel-equiv-pill">Power Query Append</span>
          </div>

          <div class="smart-ws-body">
            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">1</span>${ar ? "اختر الشيتات المراد دمجها (شيتين على الأقل)" : "Select Sheets to Stack (2 or more)"}</span>
              </div>
              <div class="check-pills-wrap">
                <div class="check-pills-bar">
                  <span class="muted-text">${ar ? "الشيتات المحددة" : "Selected sheets"} <span id="apSelCount" class="count-pill">0</span></span>
                  <div class="check-pills-actions">
                    <button type="button" id="apSelectAll" class="mini-link-btn">${ar ? "تحديد الكل" : "Select All"}</button>
                    <button type="button" id="apClearAll" class="mini-link-btn">${ar ? "مسح" : "Clear"}</button>
                  </div>
                </div>
                <div class="check-pills-grid">${sheetPills}</div>
              </div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">2</span>${ar ? "محاذاة الأعمدة وإعدادات الإخراج" : "Column Alignment & Output"}</span>
              </div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "التعامل مع اختلاف الأعمدة" : "Column Alignment Mode"}</label>
                  <div id="apAlignSeg" class="segmented-control">
                    <button type="button" class="segmented-btn active" data-val="union">${ar ? "كل الأعمدة (Union)" : "All Columns (Union)"}</button>
                    <button type="button" class="segmented-btn" data-val="intersection">${ar ? "المشتركة فقط" : "Shared Only"}</button>
                  </div>
                </div>
                <div class="form-group">
                  <label>${ar ? "اسم الشيت الموحد الجديد" : "Unified Output Sheet Name"}</label>
                  <input id="apOutName" class="input" value="${ar ? "شيت_موحد" : "Master_Combined"}" />
                </div>
              </div>

              <label class="toggle-row">
                <span class="toggle-row-text">
                  <span class="toggle-row-title">${ar ? "إضافة عمود «مصدر الشيت» لكل صف" : "Add 'Source Sheet' tracking column"}</span>
                  <span class="toggle-row-sub">${ar ? "يحفظ اسم الشيت الأصلي بجانب كل سجل لتسهيل التصفية والتحليل" : "Keeps original sheet name on every row for easy filtering"}</span>
                </span>
                <span class="toggle-switch">
                  <input type="checkbox" id="apIncludeSrc" checked />
                  <span class="toggle-slider"></span>
                </span>
              </label>

              <div class="live-preview-box">
                <div class="live-preview-title">${svgIcon("eye", 14)} ${ar ? "معاينة سريعة للدمج" : "Stack Preview"}</div>
                <div id="apLivePreview" class="live-preview-content"></div>
              </div>
            </div>
          </div>

          <div class="smart-ws-footer">
            <span class="smart-ws-footer-note">${svgIcon("check", 15)} ${ar ? "لا يغيّر الشيتات الأصلية — ينشئ شيتاً موحداً جديداً" : "Non-destructive — creates a brand-new unified sheet"}</span>
            <button type="button" id="runAppendSheetsBtn" class="btn btn-primary">
              ${svgIcon("layers", 16)}
              <span>${ar ? "دمج الشيتات المحددة الآن" : "Append Selected Sheets"}</span>
            </button>
          </div>
        `;

        wireSegmented(ws, "#apAlignSeg");

        function updateAppendPreview() {
          const checked = Array.from(ws.querySelectorAll(".ap-sheet-chk:checked"));
          ws.querySelector("#apSelCount").textContent = String(checked.length);
          const totalRows = checked.reduce((acc, el) => acc + (Number(el.dataset.rows) || 0), 0);
          const box = ws.querySelector("#apLivePreview");
          if (checked.length < 2) {
            box.innerHTML = `<span class="muted-text">${ar ? "اختر شيتين على الأقل للدمج" : "Pick at least 2 sheets to stack"}</span>`;
          } else {
            box.innerHTML =
              checked.map((c) => `<span class="preview-token">${escapeHtml(c.value)}</span>`).join(`<span class="muted-text">+</span>`) +
              `<span class="preview-token accent">${ar ? `= ${totalRows.toLocaleString()} سجل إجمالي` : `= ${totalRows.toLocaleString()} total rows`}</span>`;
          }
        }

        ws.querySelectorAll(".ap-sheet-chk").forEach((c) => c.addEventListener("change", updateAppendPreview));
        ws.querySelector("#apSelectAll").addEventListener("click", () => {
          ws.querySelectorAll(".ap-sheet-chk").forEach((c) => (c.checked = true));
          updateAppendPreview();
        });
        ws.querySelector("#apClearAll").addEventListener("click", () => {
          ws.querySelectorAll(".ap-sheet-chk").forEach((c) => (c.checked = false));
          updateAppendPreview();
        });
        updateAppendPreview();

        ws.querySelector("#runAppendSheetsBtn").addEventListener("click", async () => {
          const sheet_names = Array.from(ws.querySelectorAll(".ap-sheet-chk:checked")).map((c) => c.value);
          if (sheet_names.length < 2) {
            return showToast(ar ? "اختر شيتين على الأقل للدمج" : "Select at least 2 sheets", "warn");
          }
          try {
            const res = await api("/api/smart/append-sheets", {
              method: "POST",
              body: {
                sheet_names,
                align_mode: getSegmentedVal(ws, "#apAlignSeg", "union"),
                include_source_col: ws.querySelector("#apIncludeSrc").checked,
                new_sheet_name: ws.querySelector("#apOutName").value.trim() || null,
              },
            });
            state.workbook = res.workbook;
            showToast(
              ar
                ? `تم دمج ${res.merged_sheets_count} شيتات (${res.total_rows} سجل) في «${res.new_sheet_name}»!`
                : `Stacked ${res.merged_sheets_count} sheets (${res.total_rows} rows) into '${res.new_sheet_name}'!`
            );
            openSheetPage(res.new_sheet_name, "data");
          } catch (err) {
            showToast(err.message, "error");
          }
        });
        return;
      }

      // =====================================================
      // 5) SMART FILTER & EXTRACT TO NEW SHEET (Multi-Rule Visual FILTER)
      // =====================================================
      if (toolId === "filter") {
        const colChecks = meta.columns
          .map(
            (c) => `
            <label class="check-pill">
              <input type="checkbox" class="sf-col-chk" value="${escapeHtml(c)}" checked />
              <span>${escapeHtml(c)}</span>
            </label>`
          )
          .join("");

        ws.innerHTML = `
          <div class="smart-ws-header">
            <div class="smart-ws-title-group">
              <div class="feature-icon blue" style="margin:0;flex-shrink:0;">${svgIcon("filter", 20)}</div>
              <div>
                <h3>${ar ? "استخراج شيت مفلتر بشروط متعددة" : "Extract Filtered Sheet (Multi-Condition)"}</h3>
                <p>${ar ? "أضف شرطاً أو أكثر، اختر الأعمدة المطلوبة فقط، ورتّب النتيجة في شيت مستقل جاهز للتصدير والمشاركة." : "Combine multiple filter rules, pick output columns, and sort directly into a clean standalone sheet."}</p>
              </div>
            </div>
            <span class="excel-equiv-pill">FILTER + SORT</span>
          </div>

          <div class="smart-ws-body">
            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">1</span>${ar ? "شروط الاستخراج" : "Filter Conditions"}</span>
                <div style="display:flex;align-items:center;gap:8px;">
                  <div id="sfLogicSeg" class="segmented-control" style="width:auto;">
                    <button type="button" class="segmented-btn active" data-val="and">${ar ? "كل الشروط (AND)" : "ALL (AND)"}</button>
                    <button type="button" class="segmented-btn" data-val="or">${ar ? "أي شرط (OR)" : "ANY (OR)"}</button>
                  </div>
                  <button type="button" id="sfAddCondBtn" class="btn btn-secondary btn-sm">
                    ${svgIcon("plus", 14)}
                    <span>${ar ? "شرط إضافي" : "Add Rule"}</span>
                  </button>
                </div>
              </div>
              <div id="sfRulesList" class="rule-list"></div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">2</span>${ar ? "الترتيب والأعمدة المستخرجة" : "Sorting & Output Columns"}</span>
              </div>
              <div class="form-grid-3">
                <div class="form-group">
                  <label>${ar ? "ترتيب النتيجة حسب" : "Sort By"}</label>
                  <select id="sfSortCol" class="input">
                    <option value="">${ar ? "بدون ترتيب إضافي" : "Keep original order"}</option>
                    ${srcColsOpts}
                  </select>
                </div>
                <div class="form-group">
                  <label>${ar ? "اتجاه الترتيب" : "Sort Direction"}</label>
                  <div id="sfSortDirSeg" class="segmented-control">
                    <button type="button" class="segmented-btn active" data-val="desc">${ar ? "تنازلي ↓" : "Desc ↓"}</button>
                    <button type="button" class="segmented-btn" data-val="asc">${ar ? "تصاعدي ↑" : "Asc ↑"}</button>
                  </div>
                </div>
                <div class="form-group">
                  <label>${ar ? "اسم الشيت المستخرج الجديد" : "New Extracted Sheet Name"}</label>
                  <input id="sfNewName" class="input" value="${escapeHtml(ar ? `مستخرج_${meta.name}` : `Extracted_${meta.name}`)}" />
                </div>
              </div>

              <div class="check-pills-wrap">
                <div class="check-pills-bar">
                  <span class="muted-text">${ar ? "الأعمدة المضمّنة في الشيت الجديد" : "Columns to include"}</span>
                  <div class="check-pills-actions">
                    <button type="button" id="sfColsAll" class="mini-link-btn">${ar ? "تحديد الكل" : "All"}</button>
                    <button type="button" id="sfColsNone" class="mini-link-btn">${ar ? "مسح" : "Clear"}</button>
                  </div>
                </div>
                <div class="check-pills-grid">${colChecks}</div>
              </div>
            </div>
          </div>

          <div class="smart-ws-footer">
            <span class="smart-ws-footer-note">${svgIcon("check", 15)} ${ar ? "يمكنك الضغط على أي قيمة مقترحة أسفل الحقل لتعبئتها فوراً" : "Click any suggested sample chip to fill filter values fast"}</span>
            <button type="button" id="runSmartFilterSheetBtn" class="btn btn-primary">
              ${svgIcon("filter", 16)}
              <span>${ar ? "توليد الشيت المفلتر الآن" : "Create Filtered Sheet"}</span>
            </button>
          </div>
        `;

        wireSegmented(ws, "#sfLogicSeg");
        wireSegmented(ws, "#sfSortDirSeg");

        const rulesList = ws.querySelector("#sfRulesList");

        function addFilterRow() {
          const idx = rulesList.children.length + 1;
          const row = document.createElement("div");
          row.className = "rule-row-card";
          row.innerHTML = `
            <span class="rule-index-badge">#${idx}</span>
            <div class="form-group">
              <label>${ar ? "العمود" : "Column"}</label>
              <select class="input sf-r-col">${srcColsOpts}</select>
            </div>
            <div class="form-group">
              <label>${ar ? "الشرط" : "Condition"}</label>
              <select class="input sf-r-op">${filterOpOptionsHtml()}</select>
            </div>
            <div class="form-group sf-r-val-wrap">
              <label>${ar ? "القيمة" : "Value"}</label>
              <div style="display:flex;gap:6px;">
                <input class="input sf-r-val" placeholder="${ar ? "اكتب القيمة أو اختر أدناه" : "Value or pick below"}" />
                <input class="input sf-r-val2 hidden" placeholder="${ar ? "إلى..." : "To..."}" />
              </div>
              <div class="sample-chips sf-r-samples"></div>
            </div>
            <button type="button" class="icon-btn danger sf-r-del" title="${ar ? "حذف الشرط" : "Remove"}" style="height:40px;width:40px;">
              ${svgIcon("trash", 15)}
            </button>
          `;
          const colSel = row.querySelector(".sf-r-col");
          const opSel = row.querySelector(".sf-r-op");
          const valInp = row.querySelector(".sf-r-val");
          const val2Inp = row.querySelector(".sf-r-val2");
          const samplesBox = row.querySelector(".sf-r-samples");

          function syncRowSamples() {
            samplesBox.innerHTML = sampleChipsHtml(meta, colSel.value, true);
            samplesBox.querySelectorAll("[data-pick-val]").forEach((ch) => {
              ch.addEventListener("click", () => {
                valInp.value = ch.dataset.pickVal;
              });
            });
          }
          colSel.addEventListener("change", syncRowSamples);
          opSel.addEventListener("change", () => {
            const hideVal = opSel.value === "empty" || opSel.value === "not_empty";
            valInp.classList.toggle("hidden", hideVal);
            samplesBox.classList.toggle("hidden", hideVal);
            val2Inp.classList.toggle("hidden", opSel.value !== "between");
          });
          row.querySelector(".sf-r-del").addEventListener("click", () => {
            if (rulesList.children.length <= 1) return;
            row.remove();
            Array.from(rulesList.children).forEach((el, i) => {
              const badge = el.querySelector(".rule-index-badge");
              if (badge) badge.textContent = `#${i + 1}`;
            });
          });
          syncRowSamples();
          rulesList.appendChild(row);
        }

        addFilterRow();
        ws.querySelector("#sfAddCondBtn").addEventListener("click", addFilterRow);
        ws.querySelector("#sfColsAll").addEventListener("click", () => ws.querySelectorAll(".sf-col-chk").forEach((c) => (c.checked = true)));
        ws.querySelector("#sfColsNone").addEventListener("click", () => ws.querySelectorAll(".sf-col-chk").forEach((c) => (c.checked = false)));

        ws.querySelector("#runSmartFilterSheetBtn").addEventListener("click", async () => {
          const filters = Array.from(rulesList.querySelectorAll(".rule-row-card")).map((r) => ({
            column: r.querySelector(".sf-r-col").value,
            op: r.querySelector(".sf-r-op").value,
            value: r.querySelector(".sf-r-val").value,
            value2: r.querySelector(".sf-r-val2").value,
          }));
          const columns = Array.from(ws.querySelectorAll(".sf-col-chk:checked")).map((c) => c.value);
          if (!columns.length) {
            return showToast(ar ? "اختر عموداً واحداً على الأقل للشيت الناتج" : "Select at least one output column", "warn");
          }
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/filter-to-sheet`, {
              method: "POST",
              body: {
                filters,
                filter_logic: getSegmentedVal(ws, "#sfLogicSeg", "and"),
                columns,
                sort_by: ws.querySelector("#sfSortCol").value || null,
                sort_dir: getSegmentedVal(ws, "#sfSortDirSeg", "desc"),
                new_sheet_name: ws.querySelector("#sfNewName").value.trim() || `Filtered_${meta.name}`,
              },
            });
            state.workbook = res.workbook;
            showToast(
              ar
                ? `تم استخراج ${res.extracted_rows} سجل في الشيت الجديد «${res.new_sheet_name}»!`
                : `Extracted ${res.extracted_rows} rows into '${res.new_sheet_name}'!`
            );
            openSheetPage(res.new_sheet_name, "data");
          } catch (err) {
            showToast(err.message, "error");
          }
        });
        return;
      }

      // =====================================================
      // 6) NEW: SPLIT SHEET INTO MULTIPLE SHEETS BY CATEGORY
      // =====================================================
      if (toolId === "splitSheet") {
        ws.innerHTML = `
          <div class="smart-ws-header">
            <div class="smart-ws-title-group">
              <div class="feature-icon emerald" style="margin:0;flex-shrink:0;">${svgIcon("splitSheet", 20)}</div>
              <div>
                <h3>${ar ? "توزيع الشيت تلقائياً إلى عدة شيتات" : "Split Sheet Into Multiple Sheets"}</h3>
                <p>${ar ? "يقسّم شيتاً واحداً إلى شيتات مستقلة تلقائياً (مثلاً شيت لكل مدينة أو فرع أو مندوب) بضغطة زر — بديل ماكرو VBA المعقد." : "Automatically split one master sheet into separate sheets — one per unique category, branch, or status — zero VBA macros."}</p>
              </div>
            </div>
            <span class="excel-equiv-pill">VBA Split Macro</span>
          </div>

          <div class="smart-ws-body">
            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">1</span>${ar ? "اختر عمود التوزيع (التصنيف)" : "Choose Grouping Column"}</span>
              </div>
              <div class="form-group">
                <label>${ar ? "توزيع السجلات حسب قيم العمود:" : "Split rows by unique values in:"}</label>
                <select id="ssGroupCol" class="input">${srcColsOpts}</select>
              </div>
              <div class="live-preview-box">
                <div class="live-preview-title">${svgIcon("eye", 14)} ${ar ? "معاينة الشيتات التي سيتم إنشاؤها" : "Sheets Preview"}</div>
                <div id="ssLivePreview" class="live-preview-content"></div>
              </div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">2</span>${ar ? "التسمية والحد الأقصى" : "Naming & Limits"}</span>
              </div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "بادئة اختيارية لأسماء الشيتات" : "Optional Sheet Name Prefix"}</label>
                  <input id="ssPrefix" class="input" placeholder="${ar ? "مثال: فرع أو 2026 (اختياري)" : "e.g. Branch or Q1 (optional)"}" />
                </div>
                <div class="form-group">
                  <label>${ar ? "الحد الأقصى لعدد الشيتات المنشأة" : "Maximum Sheets to Create"}</label>
                  <input id="ssMaxSheets" type="number" min="1" max="40" class="input" value="15" />
                </div>
              </div>
              <label class="toggle-row">
                <span class="toggle-row-text">
                  <span class="toggle-row-title">${ar ? "إنشاء شيت مستقل للصفوف الفارغة" : "Include empty values as a separate sheet"}</span>
                  <span class="toggle-row-sub">${ar ? "تضمين السجلات التي لا تحتوي على قيمة في عمود التوزيع" : "Also generate a sheet for rows with blank values"}</span>
                </span>
                <span class="toggle-switch">
                  <input type="checkbox" id="ssIncludeEmpty" />
                  <span class="toggle-slider"></span>
                </span>
              </label>
            </div>
          </div>

          <div class="smart-ws-footer">
            <span class="smart-ws-footer-note">${svgIcon("check", 15)} ${ar ? "يبقى الشيت الأصلي كما هو وتضاف الشيتات الجديدة للقائمة الجانبية" : "Keeps the original sheet untouched and appends new sheets"}</span>
            <button type="button" id="runSplitSheetBtn" class="btn btn-primary">
              ${svgIcon("splitSheet", 16)}
              <span>${ar ? "توزيع وإنشاء الشيتات الآن" : "Split Into Sheets Now"}</span>
            </button>
          </div>
        `;

        if (meta.recommended_group_col) ws.querySelector("#ssGroupCol").value = meta.recommended_group_col;

        function updateSplitPreview() {
          const col = ws.querySelector("#ssGroupCol").value;
          const prefix = ws.querySelector("#ssPrefix").value.trim();
          const maxN = Math.max(1, Math.min(40, Number(ws.querySelector("#ssMaxSheets").value) || 15));
          const samples = ((meta.sample_values || {})[col] || []).slice(0, 8);
          const totalUniq = (meta.unique_counts || {})[col] || samples.length;
          const willCreate = Math.min(totalUniq, maxN);
          const box = ws.querySelector("#ssLivePreview");
          if (!totalUniq) {
            box.innerHTML = `<span class="muted-text">${ar ? "لا توجد قيم للتوزيع في هذا العمود" : "No unique values found in this column"}</span>`;
            return;
          }
          const tokens = samples
            .slice(0, willCreate)
            .map((v) => `<span class="preview-token">${escapeHtml(prefix ? `${prefix}_${v}` : v)}</span>`)
            .join("");
          const more = totalUniq > samples.length ? `<span class="muted-text">+${totalUniq - samples.length}</span>` : "";
          box.innerHTML = `<span class="preview-token accent">${ar ? `سيتم إنشاء ${willCreate} شيت` : `Will create ${willCreate} sheet(s)`}</span>${tokens}${more}`;
        }

        ws.querySelector("#ssGroupCol").addEventListener("change", updateSplitPreview);
        ws.querySelector("#ssPrefix").addEventListener("input", updateSplitPreview);
        ws.querySelector("#ssMaxSheets").addEventListener("input", updateSplitPreview);
        updateSplitPreview();

        ws.querySelector("#runSplitSheetBtn").addEventListener("click", async () => {
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/split-sheet`, {
              method: "POST",
              body: {
                group_col: ws.querySelector("#ssGroupCol").value,
                max_sheets: Number(ws.querySelector("#ssMaxSheets").value) || 15,
                prefix: ws.querySelector("#ssPrefix").value.trim() || null,
                include_empty: ws.querySelector("#ssIncludeEmpty").checked,
              },
            });
            state.workbook = res.workbook;
            showToast(
              ar
                ? `تم إنشاء ${res.total_created} شيت مستقل بنجاح!`
                : `Created ${res.total_created} separate sheet(s)!`
            );
            if (res.created_sheets && res.created_sheets.length) {
              openSheetPage(res.created_sheets[0], "data");
            } else {
              renderSidebar();
            }
          } catch (err) {
            showToast(err.message, "error");
          }
        });
        return;
      }

      // =====================================================
      // 7) NEW: CONDITIONAL RULES BUILDER (Visual Nested IF / IFS)
      // =====================================================
      if (toolId === "rules") {
        ws.innerHTML = `
          <div class="smart-ws-header">
            <div class="smart-ws-title-group">
              <div class="feature-icon rose" style="margin:0;flex-shrink:0;">${svgIcon("rules", 20)}</div>
              <div>
                <h3>${ar ? "التصنيف الشرطي الذكي (بديل معادلات IF المتداخلة)" : "Smart Conditional Rules (Visual IF / IFS)"}</h3>
                <p>${ar ? "أنشئ عمود تصنيف أو أولوية تلقائياً عبر قواعد مرتبة (مثلاً: إذا المبلغ ≥ 5000 → VIP، وإلا إذا ≥ 1000 → مهم، وغير ذلك → عادي)." : "Build ordered IF / IFS rules visually without writing nested Excel formulas — great for tiers, alerts, and priorities."}</p>
              </div>
            </div>
            <span class="excel-equiv-pill">IF / IFS Builder</span>
          </div>

          <div class="smart-ws-body">
            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">1</span>${ar ? "اسم العمود الناتج والقيمة الافتراضية" : "Result Column & Fallback Value"}</span>
              </div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "اسم عمود التصنيف الجديد" : "New Tag / Category Column"}</label>
                  <input id="crColName" class="input" value="${ar ? "التصنيف الذكي" : "Smart Category"}" />
                </div>
                <div class="form-group">
                  <label>${ar ? "القيمة الافتراضية (إذا لم يتحقق أي شرط)" : "Default / Else Value"}</label>
                  <input id="crDefaultVal" class="input" value="${ar ? "عادي" : "Standard"}" />
                </div>
              </div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">2</span>${ar ? "القواعد الشرطية حسب الأولوية (أول قاعدة مطابقة تُطبّق)" : "Ordered Rules (First Match Wins)"}</span>
                <button type="button" id="crAddRuleBtn" class="btn btn-secondary btn-sm">
                  ${svgIcon("plus", 14)}
                  <span>${ar ? "إضافة قاعدة" : "Add Rule"}</span>
                </button>
              </div>
              <div id="crRulesList" class="rule-list"></div>
            </div>

            <div class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">3</span>${ar ? "مكان حفظ النتيجة" : "Output Destination"}</span>
              </div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "طريقة الإخراج" : "Output Mode"}</label>
                  <div id="crModeSeg" class="segmented-control">
                    <button type="button" class="segmented-btn active" data-val="in_place">${ar ? "إضافة كعمود هنا" : "Add Column Here"}</button>
                    <button type="button" class="segmented-btn" data-val="new_sheet">${ar ? "شيت جديد" : "New Sheet"}</button>
                  </div>
                </div>
                <div class="form-group hidden" id="crNewNameWrap">
                  <label>${ar ? "اسم الشيت الجديد" : "New Sheet Name"}</label>
                  <input id="crNewName" class="input" value="${escapeHtml(ar ? `تصنيف_${meta.name}` : `Tagged_${meta.name}`)}" />
                </div>
              </div>
            </div>
          </div>

          <div class="smart-ws-footer">
            <span class="smart-ws-footer-note">${svgIcon("check", 15)} ${ar ? "يدعم التراجع Undo فوراً عند الإضافة داخل نفس الشيت" : "Supports instant Undo when added to the current sheet"}</span>
            <button type="button" id="runCondRulesBtn" class="btn btn-primary">
              ${svgIcon("rules", 16)}
              <span>${ar ? "تطبيق القواعد وتوليد العمود" : "Apply Conditional Rules"}</span>
            </button>
          </div>
        `;

        wireSegmented(ws, "#crModeSeg", (val) => {
          ws.querySelector("#crNewNameWrap").classList.toggle("hidden", val !== "new_sheet");
        });

        const crList = ws.querySelector("#crRulesList");
        const defaultNumCol = meta.recommended_value_col || meta.columns[0];

        function addCondRuleRow(preset = {}) {
          const idx = crList.children.length + 1;
          const row = document.createElement("div");
          row.className = "rule-row-card rule-if-card";
          row.innerHTML = `
            <span class="rule-index-badge">${ar ? `ق${idx}` : `R${idx}`}</span>
            <div class="form-group">
              <label>${ar ? "إذا كان العمود" : "If Column"}</label>
              <select class="input cr-col">${srcColsOpts}</select>
            </div>
            <div class="form-group">
              <label>${ar ? "الشرط" : "Condition"}</label>
              <select class="input cr-op">${filterOpOptionsHtml()}</select>
            </div>
            <div class="form-group">
              <label>${ar ? "القيمة" : "Value"}</label>
              <div style="display:flex;gap:5px;">
                <input class="input cr-val" placeholder="${ar ? "مثال: 5000" : "e.g. 5000"}" />
                <input class="input cr-val2 hidden" placeholder="${ar ? "إلى" : "To"}" />
              </div>
              <div class="sample-chips cr-samples"></div>
            </div>
            <div class="form-group">
              <label>${ar ? "النتيجة (التسمية)" : "Then Assign"}</label>
              <input class="input cr-label" placeholder="${ar ? "مثال: VIP" : "e.g. VIP"}" />
            </div>
            <button type="button" class="icon-btn danger cr-del" title="${ar ? "حذف" : "Remove"}" style="height:40px;width:40px;">
              ${svgIcon("trash", 15)}
            </button>
          `;
          const colSel = row.querySelector(".cr-col");
          const opSel = row.querySelector(".cr-op");
          const valInp = row.querySelector(".cr-val");
          const val2Inp = row.querySelector(".cr-val2");
          const labelInp = row.querySelector(".cr-label");
          const samplesBox = row.querySelector(".cr-samples");

          if (preset.column) colSel.value = preset.column;
          if (preset.op) opSel.value = preset.op;
          if (preset.value !== undefined) valInp.value = preset.value;
          if (preset.label !== undefined) labelInp.value = preset.label;

          function syncSamples() {
            samplesBox.innerHTML = sampleChipsHtml(meta, colSel.value, true);
            samplesBox.querySelectorAll("[data-pick-val]").forEach((ch) => {
              ch.addEventListener("click", () => (valInp.value = ch.dataset.pickVal));
            });
          }
          colSel.addEventListener("change", syncSamples);
          opSel.addEventListener("change", () => {
            const hide = opSel.value === "empty" || opSel.value === "not_empty";
            valInp.classList.toggle("hidden", hide);
            samplesBox.classList.toggle("hidden", hide);
            val2Inp.classList.toggle("hidden", opSel.value !== "between");
          });
          row.querySelector(".cr-del").addEventListener("click", () => {
            if (crList.children.length <= 1) return;
            row.remove();
            Array.from(crList.children).forEach((el, i) => {
              const b = el.querySelector(".rule-index-badge");
              if (b) b.textContent = ar ? `ق${i + 1}` : `R${i + 1}`;
            });
          });
          syncSamples();
          crList.appendChild(row);
        }

        addCondRuleRow({
          column: defaultNumCol,
          op: meta.numeric_columns.includes(defaultNumCol) ? "gte" : "equals",
          value: meta.numeric_columns.includes(defaultNumCol) ? "5000" : "",
          label: ar ? "مرتفع / VIP" : "High / VIP",
        });
        ws.querySelector("#crAddRuleBtn").addEventListener("click", () => addCondRuleRow({ column: defaultNumCol }));

        ws.querySelector("#runCondRulesBtn").addEventListener("click", async () => {
          const rules = Array.from(crList.querySelectorAll(".rule-row-card")).map((r) => ({
            column: r.querySelector(".cr-col").value,
            op: r.querySelector(".cr-op").value,
            value: r.querySelector(".cr-val").value,
            value2: r.querySelector(".cr-val2").value,
            label: r.querySelector(".cr-label").value.trim(),
          }));
          if (!rules.some((r) => r.label)) {
            return showToast(ar ? "أدخل تسمية النتيجة لقاعدة واحدة على الأقل" : "Enter a result label for at least one rule", "warn");
          }
          const mode = getSegmentedVal(ws, "#crModeSeg", "in_place");
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/conditional-rules`, {
              method: "POST",
              body: {
                result_col_name: ws.querySelector("#crColName").value.trim() || (ar ? "التصنيف الذكي" : "Smart Category"),
                rules,
                default_value: ws.querySelector("#crDefaultVal").value,
                mode,
                new_sheet_name: mode === "new_sheet" ? ws.querySelector("#crNewName").value.trim() || null : null,
              },
            });
            state.workbook = res.workbook;
            showToast(
              ar
                ? `تم إنشاء «${res.result_column}» — طابقت القواعد ${res.matched_rows} سجل!`
                : `Created '${res.result_column}' — ${res.matched_rows} row(s) matched rules!`
            );
            openSheetPage(res.target_sheet_name, "data");
          } catch (err) {
            showToast(err.message, "error");
          }
        });
        return;
      }

      // =====================================================
      // 8) SPLIT / COMBINE COLUMNS (With Live Row-1 Preview)
      // =====================================================
      if (toolId === "transform") {
        const colChecks = meta.columns
          .map(
            (c, i) => `
            <label class="check-pill">
              <input type="checkbox" class="tr-comb-chk" value="${escapeHtml(c)}" ${i < 2 ? "checked" : ""} />
              <span>${escapeHtml(c)}</span>
            </label>`
          )
          .join("");

        ws.innerHTML = `
          <div class="smart-ws-header">
            <div class="smart-ws-title-group">
              <div class="feature-icon purple" style="margin:0;flex-shrink:0;">${svgIcon("columns", 20)}</div>
              <div>
                <h3>${ar ? "تقسيم عمود أو دمج عدة أعمدة" : "Split or Combine Columns"}</h3>
                <p>${ar ? "فكّك عموداً نصياً إلى عدة أعمدة حسب فاصل محدد (Text to Columns) أو ادمج عمودين فأكثر مع معاينة فورية للنتيجة." : "Split one column into multiple columns by delimiter or combine multiple columns with an instant live preview."}</p>
              </div>
            </div>
            <span class="excel-equiv-pill">TEXTSPLIT / CONCAT</span>
          </div>

          <div class="smart-ws-body">
            <div id="trModeSeg" class="segmented-control">
              <button type="button" class="segmented-btn active" data-val="split">${ar ? "تقسيم عمود (Split)" : "Split Column"}</button>
              <button type="button" class="segmented-btn" data-val="combine">${ar ? "دمج أعمدة (Combine)" : "Combine Columns"}</button>
            </div>

            <!-- Split Panel -->
            <div id="trSplitPane" class="smart-step">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">1</span>${ar ? "إعدادات تقسيم العمود" : "Split Settings"}</span>
              </div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "العمود المراد تقسيمه" : "Column to Split"}</label>
                  <select id="trSplitCol" class="input">${srcColsOpts}</select>
                </div>
                <div class="form-group">
                  <label>${ar ? "الفاصل (Delimiter)" : "Delimiter"}</label>
                  <input id="trSplitDelim" class="input" value="-" placeholder="${ar ? "مثل - أو مسافة أو ," : "e.g. - or space or ,"}" />
                  <div class="sample-chips">
                    <button type="button" class="sample-chip tr-delim-chip" data-d="-">-</button>
                    <button type="button" class="sample-chip tr-delim-chip" data-d=" ">${ar ? "مسافة" : "Space"}</button>
                    <button type="button" class="sample-chip tr-delim-chip" data-d=",">,</button>
                    <button type="button" class="sample-chip tr-delim-chip" data-d="/">/</button>
                  </div>
                </div>
              </div>
              <div class="live-preview-box">
                <div class="live-preview-title">${svgIcon("eye", 14)} ${ar ? "معاينة حية للصف الأول" : "Live Row-1 Preview"}</div>
                <div id="trSplitPreview" class="live-preview-content"></div>
              </div>
            </div>

            <!-- Combine Panel -->
            <div id="trCombinePane" class="smart-step hidden">
              <div class="smart-step-head">
                <span class="smart-step-label"><span class="step-num">1</span>${ar ? "اختر الأعمدة والفاصل للدمج" : "Select Columns & Separator"}</span>
              </div>
              <div class="check-pills-grid">${colChecks}</div>
              <div class="form-grid-2">
                <div class="form-group">
                  <label>${ar ? "الفاصل بين القيم" : "Separator"}</label>
                  <input id="trCombSep" class="input" value=" — " />
                </div>
                <div class="form-group">
                  <label>${ar ? "اسم العمود المدمج الجديد" : "New Combined Column Name"}</label>
                  <input id="trCombName" class="input" placeholder="${ar ? "اختياري (يُسمّى تلقائياً)" : "Optional (auto-named)"}" />
                </div>
              </div>
              <div class="live-preview-box">
                <div class="live-preview-title">${svgIcon("eye", 14)} ${ar ? "معاينة حية للصف الأول" : "Live Row-1 Preview"}</div>
                <div id="trCombPreview" class="live-preview-content"></div>
              </div>
            </div>
          </div>

          <div class="smart-ws-footer">
            <span class="smart-ws-footer-note">${svgIcon("check", 15)} ${ar ? "يضيف الأعمدة الجديدة بدون حذف الأعمدة الأصلية ويدعم التراجع" : "Keeps original columns intact and supports Undo"}</span>
            <button type="button" id="runTransformBtn" class="btn btn-primary">
              ${svgIcon("columns", 16)}
              <span id="runTransformBtnLabel">${ar ? "تقسيم العمود الآن" : "Split Column Now"}</span>
            </button>
          </div>
        `;

        const sampleRow = meta.sample_row || {};

        function updateSplitPreview() {
          const col = ws.querySelector("#trSplitCol").value;
          const delim = ws.querySelector("#trSplitDelim").value || " ";
          const raw = String(sampleRow[col] ?? "");
          const box = ws.querySelector("#trSplitPreview");
          if (!raw) {
            box.innerHTML = `<span class="muted-text">${ar ? "الصف الأول فارغ في هذا العمود" : "Row 1 is empty in this column"}</span>`;
            return;
          }
          const parts = raw.split(delim).slice(0, 6);
          box.innerHTML =
            `<span class="preview-token">${escapeHtml(raw)}</span><span class="muted-text">→</span>` +
            parts.map((p, i) => `<span class="preview-token accent">(${i + 1}) ${escapeHtml(p.trim() || "—")}</span>`).join("");
        }

        function updateCombinePreview() {
          const cols = Array.from(ws.querySelectorAll(".tr-comb-chk:checked")).map((c) => c.value);
          const sep = ws.querySelector("#trCombSep").value;
          const box = ws.querySelector("#trCombPreview");
          if (cols.length < 2) {
            box.innerHTML = `<span class="muted-text">${ar ? "اختر عمودين على الأقل" : "Select at least 2 columns"}</span>`;
            return;
          }
          const combined = cols.map((c) => String(sampleRow[c] ?? "").trim()).filter(Boolean).join(sep);
          box.innerHTML = `<span class="preview-token accent">${escapeHtml(combined || "—")}</span>`;
        }

        wireSegmented(ws, "#trModeSeg", (val) => {
          ws.querySelector("#trSplitPane").classList.toggle("hidden", val !== "split");
          ws.querySelector("#trCombinePane").classList.toggle("hidden", val !== "combine");
          ws.querySelector("#runTransformBtnLabel").textContent =
            val === "split"
              ? ar ? "تقسيم العمود الآن" : "Split Column Now"
              : ar ? "دمج الأعمدة المختارة" : "Combine Selected Columns";
        });

        ws.querySelector("#trSplitCol").addEventListener("change", updateSplitPreview);
        ws.querySelector("#trSplitDelim").addEventListener("input", updateSplitPreview);
        ws.querySelectorAll(".tr-delim-chip").forEach((ch) => {
          ch.addEventListener("click", () => {
            ws.querySelector("#trSplitDelim").value = ch.dataset.d;
            updateSplitPreview();
          });
        });
        ws.querySelectorAll(".tr-comb-chk").forEach((c) => c.addEventListener("change", updateCombinePreview));
        ws.querySelector("#trCombSep").addEventListener("input", updateCombinePreview);
        updateSplitPreview();
        updateCombinePreview();

        ws.querySelector("#runTransformBtn").addEventListener("click", async () => {
          const mode = getSegmentedVal(ws, "#trModeSeg", "split");
          try {
            if (mode === "split") {
              const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/transform`, {
                method: "POST",
                body: {
                  action: "split",
                  column: ws.querySelector("#trSplitCol").value,
                  delimiter: ws.querySelector("#trSplitDelim").value,
                },
              });
              state.workbook = res.workbook;
              showToast(ar ? `تم إنشاء الأعمدة: ${res.added_columns.join("، ")}` : `Created: ${res.added_columns.join(", ")}`);
              openSheetPage(meta.name, "data");
            } else {
              const cols = Array.from(ws.querySelectorAll(".tr-comb-chk:checked")).map((c) => c.value);
              if (cols.length < 2) {
                return showToast(ar ? "اختر عمودين على الأقل للدمج" : "Select at least 2 columns", "warn");
              }
              const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/transform`, {
                method: "POST",
                body: {
                  action: "combine",
                  columns: cols,
                  separator: ws.querySelector("#trCombSep").value,
                  new_column_name: ws.querySelector("#trCombName").value.trim() || null,
                },
              });
              state.workbook = res.workbook;
              showToast(ar ? `تم إنشاء العمود «${res.added_columns[0]}»` : `Created '${res.added_columns[0]}'`);
              openSheetPage(meta.name, "data");
            }
          } catch (err) {
            showToast(err.message, "error");
          }
        });
        return;
      }

      // =====================================================
      // 9) QUICK 1-CLICK DEMO WORKFLOWS (Clean Dedicated View)
      // =====================================================
      if (toolId === "recipes" && recipesHtml) {
        ws.innerHTML = `
          <div class="smart-ws-body" id="smartTabRecipes">
            ${recipesHtml}
          </div>
        `;
        bindRecipeButtons(ws.querySelector("#smartTabRecipes"));
      }
    }

    mountActiveSmartTool();
  }

  // --- Microsoft Graph Account Modal (for private OneDrive / SharePoint links) ---

  async function refreshGraphStatus() {
    try {
      const status = await api("/api/auth/graph/status");
      state.graphStatus = status;
      $("msStatusDot").classList.toggle("connected", status.connected);
      $("msAccountLabel").textContent = status.connected
        ? status.account_name || "Microsoft"
        : t("msAccountBtn");
      return status;
    } catch {
      return null;
    }
  }

  async function openMicrosoftAccountModal() {
    const status = await refreshGraphStatus();
    if (!status) return;

    const connectedBlock = status.connected
      ? `
        <div class="device-code-box">
          <strong>${state.lang === "ar" ? "متصل بحساب مايكروسوفت" : "Connected to Microsoft Graph"}</strong>
          <div style="margin-top:6px;">${escapeHtml(status.account_name || "")} ${status.account_email ? `(${escapeHtml(status.account_email)})` : ""}</div>
          <div class="muted-text" style="margin-top:6px;">${state.lang === "ar" ? "يمكنك الآن لصق أي رابط OneDrive أو SharePoint خاص وسيتم تحميله مباشرة!" : "You can now load private OneDrive & SharePoint Excel links directly!"}</div>
          <button id="msSignOutBtn" type="button" class="btn btn-danger btn-sm" style="margin-top:12px;">${state.lang === "ar" ? "تسجيل الخروج" : "Sign Out"}</button>
        </div>
      `
      : `
        <p class="muted-text">
          ${
            state.lang === "ar"
              ? "ملاحظة: روابط OneDrive و SharePoint المشتركة للعامة (Anyone with the link) تعمل مباشرة بدون تسجيل دخول. استخدم هذه النافذة فقط إذا كان ملف الإكسل خاصاً داخل حسابك أو شركتك."
              : "Note: Public 'Anyone with the link' OneDrive/SharePoint links work directly without sign-in. Use this only for private files."
          }
        </p>

        <div class="tool-section">
          <h4>${state.lang === "ar" ? "الطريقة 1: تسجيل الدخول عبر Azure App (Device Code)" : "Method 1: Sign In with Azure App (Device Code)"}</h4>
          <div class="form-grid-2">
            <input id="msClientId" class="input" dir="ltr" placeholder="Azure Application (Client) ID" />
            <input id="msTenantId" class="input" dir="ltr" value="common" placeholder="Tenant ID (default: common)" />
          </div>
          <button id="startDeviceFlowBtn" type="button" class="btn btn-primary btn-sm">${state.lang === "ar" ? "بدء تسجيل الدخول برمز الجهاز" : "Start Microsoft Device Login"}</button>
          <div id="deviceCodeDisplay"></div>
        </div>

        <div class="tool-section">
          <h4>${state.lang === "ar" ? "الطريقة 2: لصق Microsoft Graph Access Token مباشرة" : "Method 2: Paste Microsoft Graph Access Token"}</h4>
          <input id="msManualToken" class="input" dir="ltr" type="password" placeholder="eyJ0eXAiOiJKV1Qi..." />
          <button id="saveManualTokenBtn" type="button" class="btn btn-secondary btn-sm">${state.lang === "ar" ? "حفظ التوكن والاتصال" : "Connect with Token"}</button>
        </div>
      `;

    openModal({
      title: t("msAccountBtn"),
      bodyHtml: connectedBlock,
      onMount: (body, close) => {
        const signOutBtn = body.querySelector("#msSignOutBtn");
        if (signOutBtn) {
          signOutBtn.addEventListener("click", async () => {
            await api("/api/auth/graph/signout", { method: "POST" });
            await refreshGraphStatus();
            showToast(state.lang === "ar" ? "تم تسجيل الخروج من مايكروسوفت" : "Signed out");
            close();
          });
        }

        const tokenBtn = body.querySelector("#saveManualTokenBtn");
        if (tokenBtn) {
          tokenBtn.addEventListener("click", async () => {
            const access_token = body.querySelector("#msManualToken").value.trim();
            if (!access_token) return;
            try {
              await api("/api/auth/graph/token", { method: "POST", body: { access_token } });
              await refreshGraphStatus();
              showToast(state.lang === "ar" ? "تم الربط بحساب مايكروسوفت بنجاح!" : "Connected to Microsoft Graph!");
              close();
            } catch (err) {
              showToast(err.message, "error");
            }
          });
        }

        const deviceBtn = body.querySelector("#startDeviceFlowBtn");
        if (deviceBtn) {
          deviceBtn.addEventListener("click", async () => {
            const client_id = body.querySelector("#msClientId").value.trim();
            const tenant_id = body.querySelector("#msTenantId").value.trim() || "common";
            try {
              const st = await api("/api/auth/graph/device-code", {
                method: "POST",
                body: { client_id, tenant_id },
              });
              const dc = st.pending_device_code;
              if (dc) {
                body.querySelector("#deviceCodeDisplay").innerHTML = `
                  <div class="device-code-box" style="margin-top:8px;">
                    <div>${state.lang === "ar" ? "افتح الرابط التالي وأدخل الرمز:" : "Open this URL and enter the code:"}</div>
                    <a href="${escapeHtml(dc.verification_uri)}" target="_blank" rel="noopener" style="color:var(--blue);font-weight:700;">${escapeHtml(dc.verification_uri)}</a>
                    <div class="device-code-value">${escapeHtml(dc.user_code)}</div>
                    <div class="muted-text">${state.lang === "ar" ? "بانتظار إكمال تسجيل الدخول..." : "Waiting for sign-in confirmation..."}</div>
                  </div>
                `;
                if (state.graphPollTimer) clearInterval(state.graphPollTimer);
                state.graphPollTimer = setInterval(async () => {
                  const polled = await refreshGraphStatus();
                  if (polled && polled.connected) {
                    clearInterval(state.graphPollTimer);
                    showToast(state.lang === "ar" ? "تم تسجيل الدخول بحساب مايكروسوفت!" : "Microsoft sign-in completed!");
                    close();
                  } else if (polled && polled.flow_status === "error") {
                    clearInterval(state.graphPollTimer);
                    showToast(polled.flow_error || "Sign-in failed", "error");
                  }
                }, 2500);
              }
            } catch (err) {
              showToast(err.message, "error");
            }
          });
        }
      },
      footerButtons: [{ label: t("close"), variant: "btn-ghost", onClick: (c) => c() }],
    });
  }

  // --- Event Listeners Wiring ---

  function bindEvents() {
    $("toggleSidebarBtn").addEventListener("click", () => {
      $("sidebar").classList.toggle("collapsed");
      syncSidebarBackdrop();
    });

    if ($("closeSidebarBtn")) {
      $("closeSidebarBtn").addEventListener("click", () => {
        $("sidebar").classList.add("collapsed");
        syncSidebarBackdrop();
      });
    }

    if ($("sidebarBackdrop")) {
      $("sidebarBackdrop").addEventListener("click", () => {
        $("sidebar").classList.add("collapsed");
        syncSidebarBackdrop();
      });
    }

    const goHome = () => switchView("welcome");
    if ($("navHomeBtn")) $("navHomeBtn").addEventListener("click", goHome);
    if ($("sidebarBrandHome")) $("sidebarBrandHome").addEventListener("click", goHome);
    if ($("overviewNewFileBtn")) $("overviewNewFileBtn").addEventListener("click", goHome);

    $("themeToggleBtn").addEventListener("click", () => {
      state.theme = state.theme === "dark" ? "light" : "dark";
      applyTheme();
    });

    $("langToggleBtn").addEventListener("click", () => {
      state.lang = state.lang === "ar" ? "en" : "ar";
      applyLanguage();
    });

    $("topUrlForm").addEventListener("submit", (e) => {
      e.preventDefault();
      if ($("topUrlPopover")) $("topUrlPopover").classList.add("hidden");
      loadFromUrl($("topUrlInput").value);
    });

    if ($("topUrlPopover")) {
      $("topUrlPopover").addEventListener("click", (e) => e.stopPropagation());
    }

    if ($("toggleHeroUrlBtn") && $("heroUrlCollapse")) {
      $("toggleHeroUrlBtn").addEventListener("click", () => {
        const box = $("heroUrlCollapse");
        const willShow = box.classList.contains("hidden");
        box.classList.toggle("hidden", !willShow);
        if (willShow && $("heroUrlInput")) {
          setTimeout(() => $("heroUrlInput").focus(), 40);
        }
      });
    }

    $("heroUrlForm").addEventListener("submit", (e) => {
      e.preventDefault();
      loadFromUrl($("heroUrlInput").value);
    });

    $("refreshWbBtn").addEventListener("click", async () => {
      setLoading(true);
      try {
        const wb = await api("/api/workbook/refresh", { method: "POST" });
        onWorkbookLoaded(wb);
        showToast(state.lang === "ar" ? "تم تحديث البيانات من رابط الإكسل!" : "Refreshed from Excel link!");
      } catch (err) {
        showToast(err.message, "error", 6000);
      } finally {
        setLoading(false);
      }
    });

    $("fileUploadInput").addEventListener("change", (e) => uploadFile(e.target.files[0]));
    $("heroFileInput").addEventListener("change", (e) => uploadFile(e.target.files[0]));
    $("loadDemoBtn").addEventListener("click", loadDemoWorkbook);
    if ($("heroTemplatesBtn")) {
      $("heroTemplatesBtn").addEventListener("click", () => {
        const sec = $("templatesGallerySection");
        if (sec) sec.scrollIntoView({ behavior: "smooth", block: "start" });
      });
    }
    if ($("navTemplatesBtn")) {
      $("navTemplatesBtn").addEventListener("click", () => {
        if (window.innerWidth <= 900) {
          $("sidebar").classList.add("collapsed");
          syncSidebarBackdrop();
        }
        if (state.view === "welcome") {
          const sec = $("templatesGallerySection");
          if (sec) sec.scrollIntoView({ behavior: "smooth", block: "start" });
        } else {
          openTemplatesModal();
        }
      });
    }
    $("msAccountBtn").addEventListener("click", openMicrosoftAccountModal);

    $("navOverviewBtn").addEventListener("click", () => openView("overview"));
    if ($("topbarBrandBtn")) {
      $("topbarBrandBtn").addEventListener("click", () => openView("overview"));
    }
    if ($("bottomOverviewTab")) {
      $("bottomOverviewTab").addEventListener("click", () => openView("overview"));
    }
    if ($("navCrossAnalyticsBtn")) {
      $("navCrossAnalyticsBtn").addEventListener("click", () => openView("cross_analytics"));
    }
    if ($("overviewCrossAnalyticsBtn")) {
      $("overviewCrossAnalyticsBtn").addEventListener("click", () => openView("cross_analytics"));
    }
    if ($("bottomCrossAnalyticsTab")) {
      $("bottomCrossAnalyticsTab").addEventListener("click", () => openView("cross_analytics"));
    }

    $("addSheetSidebarBtn").addEventListener("click", () => {
      if (!state.workbook || !state.workbook.loaded) {
        showToast(state.lang === "ar" ? "حمّل ملفاً أو جرّب الملف الجاهز أولاً" : "Load a workbook first", "warn");
        return;
      }
      openCreateSheetModal();
    });
    $("overviewAddSheetBtn").addEventListener("click", openCreateSheetModal);
    if ($("bottomAddSheetBtn")) {
      $("bottomAddSheetBtn").addEventListener("click", openCreateSheetModal);
    }

    const downloadFull = () => {
      if (state.browserOnlyMode && window.BrowserWorkbookEngine) {
        window.BrowserWorkbookEngine.triggerExport("xlsx", null);
      } else {
        window.location.href = "/api/export/workbook";
      }
    };
    $("exportFullWbBtn").addEventListener("click", downloadFull);
    $("overviewExportBtn").addEventListener("click", downloadFull);
    if ($("topbarExportWbBtn")) $("topbarExportWbBtn").addEventListener("click", downloadFull);

    $("pushGraphBtn").addEventListener("click", async () => {
      setLoading(true, state.lang === "ar" ? "جاري رفع التعديلات إلى OneDrive..." : "Syncing changes to OneDrive...");
      try {
        await api("/api/workbook/push-graph", { method: "POST" });
        state.workbook.dirty = false;
        renderSidebar();
        showToast(state.lang === "ar" ? "تم حفظ التعديلات مباشرة في OneDrive!" : "Changes synced back to OneDrive!");
      } catch (err) {
        showToast(err.message, "error");
      } finally {
        setLoading(false);
      }
    });

    // Sheet Sub-tabs & Consolidated Insights Mode
    document.querySelectorAll(".tab-btn").forEach((btn) => {
      btn.addEventListener("click", () => switchSheetTab(btn.dataset.tab));
    });
    if ($("modeInsightsBtn")) {
      $("modeInsightsBtn").addEventListener("click", () => {
        switchSheetTab(state.lastInsightsTab || "dashboard");
      });
    }
    if ($("dismissEditTipBtn")) {
      $("dismissEditTipBtn").addEventListener("click", () => {
        localStorage.setItem("ep_hide_edit_tip", "1");
        if ($("inlineEditTipChip")) $("inlineEditTipChip").classList.add("hidden");
      });
    }

    // Search debounce
    let searchTimer = null;
    $("sheetSearchInput").addEventListener("input", (e) => {
      if (!state.activeSheet) return;
      const st = getSheetState(state.activeSheet);
      st.search = e.target.value;
      st.page = 1;
      clearTimeout(searchTimer);
      searchTimer = setTimeout(fetchAndRenderSheetTable, 180);
    });

    $("pageSizeSelect").addEventListener("change", (e) => {
      const st = getSheetState(state.activeSheet);
      st.pageSize = Number(e.target.value) || 50;
      st.page = 1;
      fetchAndRenderSheetTable();
    });

    $("prevPageBtn").addEventListener("click", () => {
      const st = getSheetState(state.activeSheet);
      if (st.page > 1) {
        st.page -= 1;
        fetchAndRenderSheetTable();
      }
    });

    $("nextPageBtn").addEventListener("click", () => {
      const st = getSheetState(state.activeSheet);
      st.page += 1;
      fetchAndRenderSheetTable();
    });

    // Toolbar Operations
    $("addRowBtn").addEventListener("click", () => openRowModal(null));
    if ($("pasteExcelBtn")) {
      $("pasteExcelBtn").addEventListener("click", () => {
        if (window.ExcelPasteUI) window.ExcelPasteUI.open();
      });
    }
    if ($("mobilePasteExcelBtn")) {
      $("mobilePasteExcelBtn").addEventListener("click", () => {
        if (window.ExcelPasteUI) window.ExcelPasteUI.open();
      });
    }
    $("addColumnBtn").addEventListener("click", openAddColumnModal);
    if ($("mobileAddColBtn")) {
      $("mobileAddColBtn").addEventListener("click", openAddColumnModal);
    }
    if ($("openLookupShortcutBtn")) {
      $("openLookupShortcutBtn").addEventListener("click", () => switchSheetTab("smart"));
    }
    $("openFilterBtn").addEventListener("click", openFilterModal);
    $("openToolsBtn").addEventListener("click", openCleaningToolsModal);
    $("manageColsBtn").addEventListener("click", openManageColumnsModal);

    $("bulkDeleteBtn").addEventListener("click", () => {
      const st = getSheetState(state.activeSheet);
      const ids = Array.from(st.selectedIds);
      if (!ids.length) return;
      openConfirmModal({
        title: t("deleteSelected"),
        message: `${t("confirmDelete")} (${ids.length})`,
        onConfirm: async () => {
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/rows/delete`, {
              method: "POST",
              body: { row_ids: ids },
            });
            if (res.workbook) state.workbook = res.workbook;
            st.selectedIds.clear();
            showToast(t("deletedSuccess"));
            fetchAndRenderSheetTable();
          } catch (err) {
            showToast(err.message, "error");
          }
        },
      });
    });

    $("clearSelectionBtn").addEventListener("click", () => {
      const st = getSheetState(state.activeSheet);
      st.selectedIds.clear();
      fetchAndRenderSheetTable();
    });

    // Undo / Redo
    $("undoBtn").addEventListener("click", async () => {
      try {
        const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/undo`, { method: "POST" });
        if (res.workbook) state.workbook = res.workbook;
        fetchAndRenderSheetTable();
      } catch (err) {
        showToast(err.message, "error");
      }
    });
    $("redoBtn").addEventListener("click", async () => {
      try {
        const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/redo`, { method: "POST" });
        if (res.workbook) state.workbook = res.workbook;
        fetchAndRenderSheetTable();
      } catch (err) {
        showToast(err.message, "error");
      }
    });

    // Dropdowns
    function wireDropdown(btnId, menuId) {
      const btn = $(btnId);
      const menu = $(menuId);
      if (!btn || !menu) return;
      btn.addEventListener("click", (e) => {
        e.stopPropagation();
        document.querySelectorAll(".dropdown-menu").forEach((m) => {
          if (m !== menu) m.classList.add("hidden");
        });
        menu.classList.toggle("hidden");
      });
    }
    wireDropdown("exportMenuBtn", "exportDropdown");
    wireDropdown("sheetManageBtn", "sheetManageDropdown");
    wireDropdown("tableToolsMenuBtn", "tableToolsDropdown");
    wireDropdown("toggleUrlPopoverBtn", "topUrlPopover");
    document.addEventListener("click", () => {
      document.querySelectorAll(".dropdown-menu").forEach((m) => m.classList.add("hidden"));
    });

    $("exportDropdown").querySelectorAll("[data-export]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const fmt = btn.dataset.export;
        if (fmt === "print") {
          window.print();
        } else if (state.browserOnlyMode && window.BrowserWorkbookEngine) {
          window.BrowserWorkbookEngine.triggerExport(fmt, state.activeSheet);
        } else {
          window.location.href = `/api/export/sheet/${fmt}/${encodeURIComponent(state.activeSheet)}`;
        }
      });
    });

    $("renameSheetAction").addEventListener("click", () => {
      const oldName = state.activeSheet;
      openPromptModal({
        title: t("renameSheet"),
        label: state.lang === "ar" ? "الاسم الجديد للشيت:" : "New sheet name:",
        initialValue: oldName,
        onSubmit: async (newName) => {
          if (newName === oldName) return;
          try {
            const wb = await api(`/api/sheets/${encodeURIComponent(oldName)}/rename`, {
              method: "POST",
              body: { new_name: newName },
            });
            state.workbook = wb;
            if (state.sheetState[oldName]) {
              state.sheetState[newName] = state.sheetState[oldName];
              delete state.sheetState[oldName];
            }
            openSheetPage(newName, state.activeTab);
            showToast(t("savedSuccess"));
          } catch (err) {
            showToast(err.message, "error");
          }
        },
      });
    });

    $("duplicateSheetAction").addEventListener("click", async () => {
      try {
        const wb = await api(`/api/sheets/${encodeURIComponent(state.activeSheet)}/duplicate`, {
          method: "POST",
          body: {},
        });
        state.workbook = wb;
        const newest = wb.sheets[wb.sheets.length - 1].name;
        openSheetPage(newest);
        showToast(t("savedSuccess"));
      } catch (err) {
        showToast(err.message, "error");
      }
    });

    $("deleteSheetAction").addEventListener("click", () => {
      openConfirmModal({
        title: t("deleteSheet"),
        message: `${t("confirmDelete")} (${state.activeSheet})`,
        onConfirm: async () => {
          try {
            const wb = await api(`/api/sheets/${encodeURIComponent(state.activeSheet)}`, { method: "DELETE" });
            state.workbook = wb;
            state.activeSheet = null;
            renderOverview();
            switchView("overview");
            showToast(t("deletedSuccess"));
          } catch (err) {
            showToast(err.message, "error");
          }
        },
      });
    });

    // Pivot Controls
    $("pivotAggOp").addEventListener("change", () => {
      $("pivotValueCol").disabled = $("pivotAggOp").value === "count";
      runPivot();
    });
    $("pivotGroupCol").addEventListener("change", runPivot);
    $("pivotValueCol").addEventListener("change", runPivot);
    $("runPivotBtn").addEventListener("click", runPivot);
    $("exportPivotCsvBtn").addEventListener("click", exportPivotCsv);

    // Chart Studio Controls (only 'change' on <select> elements to avoid duplicate requests)
    ["chartTypeSelect", "chartXSelect", "chartSeriesSelect", "chartAggSelect", "chartYSelect"].forEach((id) => {
      const el = $(id);
      if (!el) return;
      el.addEventListener("change", () => {
        syncChartStudioControlsVisibility();
        renderStudioChart();
      });
    });
    $("downloadChartPngBtn").addEventListener("click", () => {
      if (state.activeStudioChart) {
        state.activeStudioChart.downloadPng(`${state.activeSheet || "chart"}.png`);
      }
    });

    // Quick Guide for Non-Technical Users
    function openQuickGuideModal() {
      const ar = state.lang === "ar";
      openModal({
        title: ar ? "دليل الاستخدام السهل (بدون أي كود أو خبرة تقنية)" : "Simple Quick-Start Guide (Zero Coding Required)",
        bodyHtml: ar
          ? `
            <div class="guide-steps">
              <div class="guide-step-card">
                <span class="guide-step-num">1</span>
                <div>
                  <h4>أسهل طريقة: اسحب ملف الإكسل وأفلته هنا مباشرة</h4>
                  <p>اسحب أي ملف إكسل (<code>.xlsx</code> أو <code>.xls</code> أو <code>.csv</code>) من سطح المكتب إلى هذه النافذة، وسيتم إنشاء صفحة كاملة لكل شيت فوراً مع التعديل والإحصائيات والرسوم البيانية.</p>
                </div>
              </div>
              <div class="guide-step-card">
                <span class="guide-step-num">2</span>
                <div>
                  <h4>استوديو «الربط والأدوات الذكية» (8 أدوات تغنيك عن معادلات وماكرو إكسل)</h4>
                  <p>من تبويب <strong>الربط والأدوات الذكية</strong> اختر الأداة التي تحتاجها من القائمة الجانبية لتظهر بخطوات مرتبة مع قيم مقترحة قابلة للنقر: <strong>الربط الذكي (XLOOKUP)</strong>، <strong>مطابقة شيتين مع هامش السماح (Tolerance)</strong>، <strong>الملخص الشرطي (SUMIFS)</strong>، <strong>دمج عدة شيتات عمودياً (Append)</strong>، <strong>الاستخراج المفلتر متعدد الشروط</strong>، <strong>توزيع الشيت لعدة شيتات حسب عمود</strong>، <strong>التصنيف الشرطي (IF/IFS)</strong>، و<strong>تقسيم/دمج الأعمدة مع معاينة فورية</strong>.</p>
                </div>
              </div>
              <div class="guide-step-card">
                <span class="guide-step-num">3</span>
                <div>
                  <h4>قراءة رابط Microsoft Excel من OneDrive أو SharePoint</h4>
                  <p>افتح ملفك في Excel Online أو OneDrive ← اضغط زر <strong>مشاركة (Share)</strong> ← اجعل الصلاحية <strong>Anyone with the link (أي شخص لديه الرابط)</strong> ← انسخ الرابط والصقه في شريط الرابط.</p>
                </div>
              </div>
              <div class="guide-step-card">
                <span class="guide-step-num">4</span>
                <div>
                  <h4>تشغيله داخل برنامج Microsoft Excel نفسه (بدون بايثون ولا كود!)</h4>
                  <p>حمّل ملف الإضافة الجاهز بالزر أدناه، ثم من داخل برنامج Excel اذهب إلى <strong>Insert / Home → Add-ins → My Add-ins → Upload My Add-in</strong> واختر الملف المحمّل لتفتح اللوحة الجانبية داخل إكسل فوراً!</p>
                  <div style="margin-top:8px;display:flex;gap:8px;flex-wrap:wrap;">
                    <a href="./SheetStudio_Cloud_Manifest.xml" download="SheetStudio_Manifest.xml" class="btn btn-primary btn-sm">تحميل ملف إضافة Excel الجاهز</a>
                    <a href="./addin.html" target="_blank" class="btn btn-secondary btn-sm">معاينة لوحة إضافة Excel</a>
                  </div>
                </div>
              </div>
            </div>
          `
          : `
            <div class="guide-steps">
              <div class="guide-step-card">
                <span class="guide-step-num">1</span>
                <div>
                  <h4>Fastest Way: Drag & Drop Any Excel File Here</h4>
                  <p>Drag any <code>.xlsx</code>, <code>.xls</code>, or <code>.csv</code> file onto this window. Every worksheet instantly gets its own interactive page with CRUD, filters, formulas, KPIs, pivot tables, and charts.</p>
                </div>
              </div>
              <div class="guide-step-card">
                <span class="guide-step-num">2</span>
                <div>
                  <h4>Focused Smart Tools Studio (8 Zero-Formula Excel Power Tools)</h4>
                  <p>Open the <strong>Smart Lookup &amp; Tools</strong> tab and pick any tool from the side rail for a clean step-by-step workspace with quick-pick sample chips: <strong>Smart Lookup (XLOOKUP)</strong>, <strong>Sheet Reconciliation with Tolerance</strong>, <strong>Conditional Rollup (SUMIFS)</strong>, <strong>Append / Stack Sheets</strong>, <strong>Multi-Rule Filter Extract</strong>, <strong>Split Sheet by Category</strong>, <strong>Visual IF / IFS Conditional Rules</strong>, and <strong>Split / Combine Columns with live preview</strong>.</p>
                </div>
              </div>
              <div class="guide-step-card">
                <span class="guide-step-num">3</span>
                <div>
                  <h4>Paste a OneDrive or SharePoint Excel Link</h4>
                  <p>In Excel Online / OneDrive, click <strong>Share</strong> → choose <strong>Anyone with the link</strong> → copy the link and paste it into the URL bar.</p>
                </div>
              </div>
              <div class="guide-step-card">
                <span class="guide-step-num">4</span>
                <div>
                  <h4>Run Directly Inside Microsoft Excel (Zero Install!)</h4>
                  <p>Download the ready manifest below, then inside Excel click <strong>Home / Insert → Add-ins → My Add-ins → Upload My Add-in</strong> and pick the file!</p>
                  <div style="margin-top:8px;display:flex;gap:8px;flex-wrap:wrap;">
                    <a href="./SheetStudio_Cloud_Manifest.xml" download="SheetStudio_Manifest.xml" class="btn btn-primary btn-sm">Download Excel Add-in Manifest</a>
                    <a href="./addin.html" target="_blank" class="btn btn-secondary btn-sm">Preview Excel Taskpane</a>
                  </div>
                </div>
              </div>
            </div>
          `,
        footerButtons: [{ label: t("close"), variant: "btn-primary", onClick: (c) => c() }],
      });
    }

    if ($("quickGuideBtn")) $("quickGuideBtn").addEventListener("click", openQuickGuideModal);
    if ($("heroInstallAddinBtn")) $("heroInstallAddinBtn").addEventListener("click", openQuickGuideModal);

    // Full-Window Drag & Drop
    let dragCounter = 0;
    const dropOverlay = $("dropzoneOverlay");
    window.addEventListener("dragenter", (e) => {
      if (e.dataTransfer && Array.from(e.dataTransfer.types || []).includes("Files")) {
        e.preventDefault();
        dragCounter += 1;
        dropOverlay.classList.remove("hidden");
      }
    });
    window.addEventListener("dragover", (e) => {
      if (dragCounter > 0) e.preventDefault();
    });
    window.addEventListener("dragleave", () => {
      dragCounter = Math.max(0, dragCounter - 1);
      if (dragCounter === 0) dropOverlay.classList.add("hidden");
    });
    window.addEventListener("drop", (e) => {
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
        e.preventDefault();
        dragCounter = 0;
        dropOverlay.classList.add("hidden");
        uploadFile(e.dataTransfer.files[0]);
      }
    });

    // Modal close & Keyboard Shortcuts
    $("modalCloseBtn").addEventListener("click", closeModal);
    $("modalBackdrop").addEventListener("click", (e) => {
      if (e.target === $("modalBackdrop")) closeModal();
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && !$("modalBackdrop").classList.contains("hidden")) {
        closeModal();
        return;
      }
      const inInput = ["INPUT", "TEXTAREA", "SELECT"].includes((document.activeElement || {}).tagName);
      if (!inInput && e.key === "/" && state.view === "sheet" && state.activeTab === "data") {
        e.preventDefault();
        $("sheetSearchInput").focus();
      }
      if (!inInput && (e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "z" && state.view === "sheet") {
        e.preventDefault();
        if (e.shiftKey) {
          if (!$("redoBtn").disabled) $("redoBtn").click();
        } else if (!$("undoBtn").disabled) {
          $("undoBtn").click();
        }
      }
      if (!inInput && (e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "y" && state.view === "sheet") {
        e.preventDefault();
        if (!$("redoBtn").disabled) $("redoBtn").click();
      }
    });

    // Resize re-render charts & sidebar backdrop
    let resizeTimer = null;
    window.addEventListener("resize", () => {
      syncSidebarBackdrop();
      clearTimeout(resizeTimer);
      resizeTimer = setTimeout(() => {
        if (state.view === "overview" && state.workbook) renderOverviewChart();
        if (state.view === "cross_analytics" && window.CrossAnalyticsUI) window.CrossAnalyticsUI.rerenderCharts();
        if (state.view === "sheet" && state.activeTab === "dashboard" && window.SmartDashboardUI) window.SmartDashboardUI.rerenderCharts();
        if (state.view === "sheet" && state.activeTab === "charts") renderStudioChart();
        if (state.view === "sheet" && state.activeTab === "pivot" && state.lastPivotResult) {
          renderPivotChart(state.lastPivotResult);
        }
      }, 150);
    });
  }

  // Expose SheetStudioApp helper API for modular v2 UIs
  window.SheetStudioApp = {
    state,
    t,
    api,
    escapeHtml,
    fmtNum,
    showToast,
    openModal,
    closeModal,
    openConfirmModal,
    openPromptModal,
    setLoading,
    svgIcon,
    refreshAfterWorkbookMutation,
    openSheet: openSheetPage,
    openView,
    switchSheetTab,
    loadSheetTable: fetchAndRenderSheetTable,
    getSheetState,
    getSheetMeta,
    getActiveSheetMeta: () => getSheetMeta(state.activeSheet),
    formatCellDisplay,
    formatMetricDisplay,
    triggerSheetExport,
  };

  // --- Fullscreen Excel Dialog Bridge (Two-Way Live Sync with Microsoft Excel) ---

  function initExcelFullscreenBridge() {
    state.browserOnlyMode = true;
    if (window.innerWidth > 960) {
      $("sidebar").classList.remove("collapsed");
    }
    ["msAccountBtn", "navHomeBtn", "overviewNewFileBtn", "topUrlForm"].forEach((id) => {
      const el = $(id);
      if (el) el.classList.add("hidden");
    });
    document.querySelectorAll(".upload-trigger").forEach((el) => el.classList.add("hidden"));

    // Inject Live Excel status + Pull & Close controls into topbar
    const topRight = document.querySelector(".topbar-right");
    let statusBadge = null;
    if (topRight) {
      const wrap = document.createElement("div");
      wrap.style.cssText = "display:inline-flex;align-items:center;gap:6px;";
      wrap.innerHTML = `
        <span id="excelDialogLiveBadge" class="meta-pill" style="background:rgba(16,185,129,0.16);color:#10b981;border:1px solid rgba(16,185,129,0.4);font-weight:700;padding:4px 10px;">
          ${state.lang === "ar" ? "متصل بـ Excel مباشرة ✓" : "Live Excel Sync ✓"}
        </span>
        <button type="button" id="excelDialogPullBtn" class="btn btn-secondary btn-sm" title="${state.lang === "ar" ? "إعادة القراءة من ملف Excel المفتوح" : "Refresh from open Excel workbook"}">
          ↻ ${state.lang === "ar" ? "تحديث من Excel" : "Sync Excel"}
        </button>
        <button type="button" id="excelDialogCloseBtn" class="btn btn-primary btn-sm">
          ✓ ${state.lang === "ar" ? "تم والعودة لإكسل" : "Done"}
        </button>
      `;
      topRight.insertBefore(wrap, topRight.firstChild);
      statusBadge = $("excelDialogLiveBadge");
    }

    let channel = null;
    try {
      if (typeof BroadcastChannel !== "undefined") {
        channel = new BroadcastChannel("sheetstudio_excel_bridge");
      }
    } catch {
      channel = null;
    }

    function sendToExcelParent(obj) {
      const raw = JSON.stringify(obj);
      if (channel) {
        try { channel.postMessage(obj); } catch { /* ignore */ }
      }
      if (window.opener && !window.opener.closed) {
        try { window.opener.postMessage(obj, window.location.origin); } catch { /* ignore */ }
      }
      if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.messageParent === "function") {
        const CHUNK_LEN = 160000;
        if (raw.length <= CHUNK_LEN) {
          try { Office.context.ui.messageParent(raw); } catch { /* ignore */ }
        } else {
          const id = `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
          const total = Math.ceil(raw.length / CHUNK_LEN);
          for (let i = 0; i < total; i++) {
            try {
              Office.context.ui.messageParent(
                JSON.stringify({ __ssChunkId: id, idx: i, total, part: raw.slice(i * CHUNK_LEN, (i + 1) * CHUNK_LEN) })
              );
            } catch {
              break;
            }
          }
        }
      }
    }

    let applyingInbound = false;
    let receivedInitial = false;
    const chunks = new Map();

    function onParentMessage(rawOrObj) {
      let msg = rawOrObj;
      if (typeof rawOrObj === "string") {
        try { msg = JSON.parse(rawOrObj); } catch { return; }
      }
      if (!msg || typeof msg !== "object") return;

      if (msg.__ssChunkId) {
        let entry = chunks.get(msg.__ssChunkId);
        if (!entry) {
          entry = { total: msg.total, parts: new Array(msg.total), count: 0 };
          chunks.set(msg.__ssChunkId, entry);
        }
        if (entry.parts[msg.idx] === undefined) {
          entry.parts[msg.idx] = msg.part;
          entry.count += 1;
        }
        if (entry.count === entry.total) {
          chunks.delete(msg.__ssChunkId);
          onParentMessage(entry.parts.join(""));
        }
        return;
      }

      if (msg.type === "SS_WORKBOOK_SNAPSHOT" && msg.payload && window.BrowserWorkbookEngine) {
        applyingInbound = true;
        try {
          const snap = msg.payload;
          const wb = window.BrowserWorkbookEngine.importWorkbookSnapshot(snap);
          state.workbook = wb;
          renderSidebar();
          renderOverview();

          if (!receivedInitial && snap.initialView === "cross_analytics") {
            openView("cross_analytics");
          } else {
            const targetSheet =
              (snap.activeSheetName && wb.sheets.some((s) => s.name === snap.activeSheetName) && snap.activeSheetName) ||
              (state.activeSheet && wb.sheets.some((s) => s.name === state.activeSheet) && state.activeSheet) ||
              (wb.sheets[0] && wb.sheets[0].name);
            if (targetSheet) {
              openSheetPage(targetSheet);
              if (!receivedInitial && snap.initialView === "dashboard") {
                switchSheetTab("dashboard");
              }
            } else {
              switchView("overview");
            }
          }
          receivedInitial = true;
          setLoading(false);
          if (statusBadge) {
            statusBadge.textContent = state.lang === "ar" ? "متصل بـ Excel مباشرة ✓" : "Live Excel Sync ✓";
          }
        } finally {
          applyingInbound = false;
        }
      } else if (msg.type === "SS_SYNC_ACK") {
        if (statusBadge) {
          statusBadge.textContent = msg.ok
            ? state.lang === "ar" ? "تم الحفظ في Excel ✓" : "Saved to Excel ✓"
            : state.lang === "ar" ? "خطأ في مزامنة Excel" : "Excel Sync Error";
        }
      }
    }

    if (channel) {
      channel.onmessage = (ev) => { if (ev && ev.data) onParentMessage(ev.data); };
    }
    window.addEventListener("message", (ev) => {
      if (ev.origin && ev.origin !== window.location.origin) return;
      if (ev.data && typeof ev.data === "object" && String(ev.data.type || "").startsWith("SS_")) {
        onParentMessage(ev.data);
      }
    });

    let pushTimer = null;
    if (window.BrowserWorkbookEngine && typeof window.BrowserWorkbookEngine.onMutation === "function") {
      window.BrowserWorkbookEngine.onMutation(() => {
        if (applyingInbound) return;
        if (statusBadge) {
          statusBadge.textContent = state.lang === "ar" ? "جاري الحفظ في Excel..." : "Saving to Excel...";
        }
        clearTimeout(pushTimer);
        pushTimer = setTimeout(() => {
          sendToExcelParent({
            type: "SS_APPLY_SNAPSHOT",
            activeSheetName: state.activeSheet,
            payload: window.BrowserWorkbookEngine.exportWorkbookSnapshot(),
          });
        }, 140);
      });
    }

    $("excelDialogPullBtn")?.addEventListener("click", () => {
      setLoading(true, state.lang === "ar" ? "جاري تحديث الشيتات من Excel..." : "Syncing sheets from Excel...");
      sendToExcelParent({ type: "SS_PULL_FROM_EXCEL" });
    });
    $("excelDialogCloseBtn")?.addEventListener("click", () => {
      if (pushTimer) {
        clearTimeout(pushTimer);
        sendToExcelParent({
          type: "SS_APPLY_SNAPSHOT",
          activeSheetName: state.activeSheet,
          payload: window.BrowserWorkbookEngine.exportWorkbookSnapshot(),
        });
      }
      sendToExcelParent({ type: "SS_CLOSE_DIALOG" });
      try { window.close(); } catch { /* ignore */ }
    });

    setLoading(true, state.lang === "ar" ? "جاري استلام شيتات ملف Excel المفتوح..." : "Connecting to open Excel workbook...");

    function finishOfficeHandshake() {
      try {
        if (
          typeof Office !== "undefined" &&
          Office.context &&
          Office.context.ui &&
          typeof Office.context.ui.addHandlerAsync === "function" &&
          Office.EventType &&
          Office.EventType.DialogParentMessageReceived
        ) {
          Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => {
            if (arg && arg.message) onParentMessage(arg.message);
          });
        }
      } catch {
        // fallback to BroadcastChannel
      }
      sendToExcelParent({ type: "SS_DIALOG_READY" });
      setTimeout(() => {
        if (!receivedInitial) sendToExcelParent({ type: "SS_DIALOG_READY" });
      }, 900);
      setTimeout(() => {
        if (!receivedInitial) setLoading(false);
      }, 4500);
    }

    if (typeof Office !== "undefined" && Office.onReady) {
      Office.onReady(() => finishOfficeHandshake());
    } else {
      const s = document.createElement("script");
      s.src = "https://appsforoffice.microsoft.com/lib/1/hosted/office.js";
      s.onload = () => {
        if (typeof Office !== "undefined" && Office.onReady) Office.onReady(() => finishOfficeHandshake());
        else finishOfficeHandshake();
      };
      s.onerror = () => finishOfficeHandshake();
      document.head.appendChild(s);
    }
  }

  // --- Bootstrap ---

  async function init() {
    $("sidebar").classList.add("collapsed");
    if ($("inlineEditTipChip") && localStorage.getItem("ep_hide_edit_tip") === "1") {
      $("inlineEditTipChip").classList.add("hidden");
    }
    syncSidebarBackdrop();
    applyTheme();
    applyLanguage();
    bindEvents();

    if (IS_EXCEL_DIALOG) {
      initExcelFullscreenBridge();
      return;
    }

    await probeBackend();
    await refreshGraphStatus();
    await loadRecentLinks();

    try {
      const wb = await api("/api/workbook");
      if (wb && wb.loaded) {
        state.workbook = wb;
        renderOverview();
        switchView("overview");
      }
    } catch {
      // stay on welcome view
    }
  }

  document.addEventListener("DOMContentLoaded", init);
})();
