/* SheetStudio Frontend SPA Controller */

(function () {
  const SHEET_COLORS = [
    "#10b981", "#3b82f6", "#8b5cf6", "#f59e0b", "#ec4899",
    "#06b6d4", "#f97316", "#6366f1", "#14b8a6", "#ef4444",
  ];

  const state = {
    lang: localStorage.getItem("ep_lang") || "ar",
    theme: localStorage.getItem("ep_theme") || "dark",
    browserOnlyMode: false,
    workbook: null,
    view: "welcome", // welcome | overview | sheet
    activeSheet: null,
    activeTab: "data", // data | analytics | pivot | charts
    sheetState: {}, // per-sheet { search, filters, sortBy, sortDir, page, pageSize, hiddenCols, selectedIds }
    lastQueryResult: null,
    lastPivotResult: null,
    activeStudioChart: null,
    graphStatus: null,
    graphPollTimer: null,
  };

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
    // Skip network probe completely on static GitHub Pages or file:// so zero 404 console errors occur!
    if (host.endsWith(".github.io") || host.endsWith(".pages.dev") || window.location.protocol === "file:") {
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
    if (state.view === "sheet" && state.activeTab === "charts") renderStudioChart();
    if (state.view === "sheet" && state.activeTab === "pivot" && state.lastPivotResult) renderPivotChart(state.lastPivotResult);
  }

  function applyLanguage() {
    document.documentElement.lang = state.lang;
    document.documentElement.dir = state.lang === "ar" ? "rtl" : "ltr";
    localStorage.setItem("ep_lang", state.lang);
    $("langToggleBtn").textContent = state.lang === "ar" ? "EN" : "ع";
    if ($("guideBtnLabel")) $("guideBtnLabel").textContent = state.lang === "ar" ? "كيف أستخدمه؟" : "How to Use";
    if ($("heroAddinLabel")) $("heroAddinLabel").textContent = state.lang === "ar" ? "تشغيل داخل برنامج Excel نفسه" : "Use Inside Microsoft Excel";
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

    if (state.workbook && state.workbook.loaded) {
      renderSidebar();
      if (state.view === "overview") renderOverview();
      if (state.view === "sheet" && state.activeSheet) {
        const meta = getSheetMeta(state.activeSheet);
        if (meta) {
          $("sheetStatsBadge").textContent = `${meta.row_count} ${t("rowsUnit")} × ${meta.col_count} ${t("colsUnit")}`;
        }
        if (state.activeTab === "data") fetchAndRenderSheetTable();
        else if (state.activeTab === "analytics") loadAndRenderAnalytics();
        else if (state.activeTab === "pivot") runPivot();
        else if (state.activeTab === "charts") renderStudioChart();
      }
    }
  }

  // --- Per-Sheet UI State ---

  function getSheetState(sheetName) {
    if (!state.sheetState[sheetName]) {
      state.sheetState[sheetName] = {
        search: "",
        filters: [],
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

  function openModal({ title, bodyHtml, footerButtons = [], onMount = null }) {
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
    $("modalBackdrop").classList.add("hidden");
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

  function renderSidebar() {
    const wb = state.workbook;
    const list = $("sheetNavList");
    const countEl = $("sidebarSheetCount");
    const footer = $("sidebarFooter");

    if (!wb || !wb.loaded) {
      countEl.textContent = "0";
      list.innerHTML = `<div class="sidebar-empty">${escapeHtml(t("noSheetsYet"))}</div>`;
      footer.classList.add("hidden");
      $("refreshWbBtn").classList.add("hidden");
      return;
    }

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

    list.innerHTML = "";
    wb.sheets.forEach((s, idx) => {
      const color = SHEET_COLORS[idx % SHEET_COLORS.length];
      const btn = document.createElement("button");
      btn.className = `nav-item ${state.view === "sheet" && state.activeSheet === s.name ? "active" : ""}`;
      btn.innerHTML = `
        <span class="sheet-dot" style="background:${color}"></span>
        <span class="nav-label" title="${escapeHtml(s.name)}">${escapeHtml(s.name)}</span>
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
    $("sheetView").classList.toggle("hidden", viewName !== "sheet");
    if (window.innerWidth <= 900) {
      $("sidebar").classList.add("collapsed");
    }
    syncSidebarBackdrop();
    renderSidebar();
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

  function onWorkbookLoaded(wb) {
    state.workbook = wb;
    state.sheetState = {};
    state.activeSheet = null;
    loadRecentLinks();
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

    setTimeout(renderOverviewChart, 40);
  }

  function renderOverviewChart() {
    const wb = state.workbook;
    if (!wb || !wb.sheets) return;
    const items = wb.sheets.map((s) => ({ label: s.name, value: s.row_count }));
    window.ExcelCharts.render($("overviewChartContainer"), { type: "bar", items });
  }

  // --- Dedicated Sheet Page ---

  function openSheetPage(sheetName, defaultTab = "data") {
    const meta = getSheetMeta(sheetName);
    if (!meta) return;

    state.activeSheet = sheetName;
    const idx = state.workbook.sheets.findIndex((s) => s.name === sheetName);
    const color = SHEET_COLORS[Math.max(idx, 0) % SHEET_COLORS.length];

    $("activeSheetIcon").style.background = color;
    $("activeSheetIcon").textContent = sheetName.trim().charAt(0).toUpperCase() || "S";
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

  function switchSheetTab(tabName) {
    state.activeTab = tabName;
    document.querySelectorAll(".tab-btn").forEach((b) => {
      b.classList.toggle("active", b.dataset.tab === tabName);
    });
    $("tabData").classList.toggle("hidden", tabName !== "data");
    $("tabAnalytics").classList.toggle("hidden", tabName !== "analytics");
    $("tabPivot").classList.toggle("hidden", tabName !== "pivot");
    $("tabCharts").classList.toggle("hidden", tabName !== "charts");

    if (tabName === "data") fetchAndRenderSheetTable();
    else if (tabName === "analytics") loadAndRenderAnalytics();
    else if (tabName === "pivot") setupPivotControls();
    else if (tabName === "charts") setupChartControls();
  }

  // --- TAB 1: Sheet Table & CRUD ---

  async function fetchAndRenderSheetTable() {
    const sheetName = state.activeSheet;
    if (!sheetName) return;
    const st = getSheetState(sheetName);

    try {
      const data = await api(`/api/sheet/${encodeURIComponent(sheetName)}/query`, {
        method: "POST",
        body: {
          search: st.search,
          filters: st.filters,
          sort_by: st.sortBy,
          sort_dir: st.sortDir,
          page: st.page,
          page_size: st.pageSize,
        },
      });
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
      showToast(err.message, "error");
    }
  }

  function formatFilterOp(op) {
    const map = {
      contains: state.lang === "ar" ? "يحتوي" : "contains",
      not_contains: state.lang === "ar" ? "لا يحتوي" : "!contains",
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
    if (!st.filters.length) {
      bar.classList.add("hidden");
      badge.classList.add("hidden");
      return;
    }
    badge.classList.remove("hidden");
    badge.textContent = String(st.filters.length);
    bar.classList.remove("hidden");
    bar.innerHTML = "";
    st.filters.forEach((f, idx) => {
      const chip = document.createElement("span");
      chip.className = "filter-chip";
      const hasVal = f.op !== "empty" && f.op !== "not_empty";
      const valHtml = hasVal ? ` <bdi>${escapeHtml(f.value ?? "")}</bdi>` : "";
      chip.innerHTML = `<span><bdi>${escapeHtml(f.column)}</bdi> <bdi>${escapeHtml(formatFilterOp(f.op))}</bdi>${valHtml}</span><button type="button" aria-label="Remove filter">×</button>`;
      chip.querySelector("button").addEventListener("click", () => {
        st.filters.splice(idx, 1);
        st.page = 1;
        fetchAndRenderSheetTable();
      });
      bar.appendChild(chip);
    });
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

  function typeBadgeSymbol(ctype) {
    if (ctype === "number") return "123";
    if (ctype === "date") return "📅";
    if (ctype === "boolean") return "✓";
    if (ctype === "email") return "@";
    return "Aa";
  }

  function renderDataTable(data, st) {
    const allCols = data.sheet.columns || [];
    const visibleCols = allCols.filter((c) => !st.hiddenCols.has(c));
    const colTypes = data.sheet.column_types || {};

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
            return `
              <th class="sortable" data-col="${escapeHtml(col)}">
                <div class="th-inner">
                  <span>${escapeHtml(col)}</span>
                  <span class="type-tag">${typeBadgeSymbol(colTypes[col])}</span>
                  ${arrow ? `<span class="sort-indicator">${arrow}</span>` : ""}
                </div>
              </th>
            `;
          })
          .join("")}
        <th class="row-actions-cell">${state.lang === "ar" ? "عمليات" : "Actions"}</th>
      </tr>
    `;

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
              <button type="button" id="emptySheetAddRowBtn" class="btn btn-primary btn-sm">+ ${escapeHtml(t("addRow"))}</button>
            </td>
          </tr>`;
        const emptyAddBtn = tbody.querySelector("#emptySheetAddRowBtn");
        if (emptyAddBtn) emptyAddBtn.addEventListener("click", () => openRowModal(null));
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
          const isNum = colTypes[col] === "number" && val !== "" && val !== null && val !== undefined;
          const display = isNum && !Number.isNaN(Number(val))
            ? Number(val).toLocaleString("en-US", { maximumFractionDigits: 4 })
            : String(val ?? "");
          html += `<td class="editable-cell ${isNum ? "num-cell" : ""}" data-row-id="${row._id}" data-col="${escapeHtml(col)}" title="${escapeHtml(String(val ?? ""))}">${escapeHtml(display)}</td>`;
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
          const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/rows/${row._id}/duplicate`, { method: "POST" });
          if (res.workbook) state.workbook = res.workbook;
          showToast(t("savedSuccess"));
          fetchAndRenderSheetTable();
        });
        tr.querySelector(".del-row-btn").addEventListener("click", async () => {
          const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/rows/delete`, {
            method: "POST",
            body: { row_ids: [row._id] },
          });
          if (res.workbook) state.workbook = res.workbook;
          st.selectedIds.delete(row._id);
          showToast(t("deletedSuccess"));
          fetchAndRenderSheetTable();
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
                  <span>${t("sumShort")}: ${window.ExcelCharts.fmtNum(stat.sum)}</span>
                  <span class="foot-sub">${t("avgShort")}: ${window.ExcelCharts.fmtNum(stat.avg)}</span>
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
    const col = td.dataset.col;
    const oldVal = row.values[col] ?? "";
    td.classList.add("editing");
    td.innerHTML = `<input class="inline-edit-input" type="text" value="${escapeHtml(oldVal)}" />`;
    const input = td.querySelector("input");
    input.focus();
    input.select();

    let finished = false;
    async function commit() {
      if (finished) return;
      finished = true;
      const newVal = input.value;
      if (String(newVal) === String(oldVal)) {
        fetchAndRenderSheetTable();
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
        fetchAndRenderSheetTable();
      }
    }

    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        commit();
      } else if (e.key === "Escape") {
        finished = true;
        fetchAndRenderSheetTable();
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
        const ctype = (meta.column_types || {})[col] || "text";
        const inputType = ctype === "number" ? "text" : ctype === "date" ? "date" : "text";
        return `
          <div class="form-group">
            <label for="rowField_${idx}">${escapeHtml(col)} <span class="type-tag">${typeBadgeSymbol(ctype)}</span></label>
            <input id="rowField_${idx}" data-col="${escapeHtml(col)}" class="input" type="${inputType}" value="${escapeHtml(val)}" />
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

    const colOptions = meta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    openModal({
      title: state.lang === "ar" ? "إضافة شرط تصفية متقدم" : "Add Advanced Filter",
      bodyHtml: `
        <div class="form-group">
          <label>${t("colName")}</label>
          <select id="fltCol" class="input">${colOptions}</select>
        </div>
        <div class="form-group">
          <label>${state.lang === "ar" ? "الشرط" : "Condition"}</label>
          <select id="fltOp" class="input">
            <option value="contains">${state.lang === "ar" ? "يحتوي على (Contains)" : "Contains"}</option>
            <option value="not_contains">${state.lang === "ar" ? "لا يحتوي على" : "Does not contain"}</option>
            <option value="equals">${state.lang === "ar" ? "يساوي (=)" : "Equals (=)"}</option>
            <option value="not_equals">${state.lang === "ar" ? "لا يساوي (≠)" : "Not equals (≠)"}</option>
            <option value="gt">${state.lang === "ar" ? "أكبر من (>)" : "Greater than (>)"}</option>
            <option value="gte">${state.lang === "ar" ? "أكبر أو يساوي (≥)" : "Greater or equal (≥)"}</option>
            <option value="lt">${state.lang === "ar" ? "أصغر من (<)" : "Less than (<)"}</option>
            <option value="lte">${state.lang === "ar" ? "أصغر أو يساوي (≤)" : "Less or equal (≤)"}</option>
            <option value="empty">${state.lang === "ar" ? "فارغ (Empty)" : "Is empty"}</option>
            <option value="not_empty">${state.lang === "ar" ? "غير فارغ (Not Empty)" : "Is not empty"}</option>
          </select>
        </div>
        <div class="form-group" id="fltValWrap">
          <label>${state.lang === "ar" ? "القيمة" : "Value"}</label>
          <input id="fltVal" class="input" placeholder="..." />
        </div>
      `,
      onMount: (body) => {
        const opSel = body.querySelector("#fltOp");
        const valWrap = body.querySelector("#fltValWrap");
        opSel.addEventListener("change", () => {
          const hideVal = opSel.value === "empty" || opSel.value === "not_empty";
          valWrap.classList.toggle("hidden", hideVal);
        });
      },
      footerButtons: [
        {
          label: state.lang === "ar" ? "مسح كل الفلاتر" : "Clear All",
          variant: "btn-ghost",
          onClick: (close) => {
            st.filters = [];
            st.page = 1;
            close();
            fetchAndRenderSheetTable();
          },
        },
        {
          label: t("apply"),
          variant: "btn-primary",
          onClick: (close) => {
            const column = $("fltCol").value;
            const op = $("fltOp").value;
            const value = $("fltVal").value;
            st.filters.push({ column, op, value });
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
          <h4>${state.lang === "ar" ? "3. تنظيف سريع للشيت" : "3. Quick Sheet Cleanup"}</h4>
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
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/tools/find-replace`, {
              method: "POST",
              body: { find_text, replace_text, column },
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
          try {
            const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/tools/remove-duplicates`, {
              method: "POST",
              body: {},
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

    const listHtml = meta.columns
      .map((col, i) => {
        const visible = !st.hiddenCols.has(col);
        return `
          <div class="col-manage-item" data-col="${escapeHtml(col)}">
            <label class="col-manage-left">
              <input type="checkbox" class="col-vis-chk" data-col="${escapeHtml(col)}" ${visible ? "checked" : ""} />
              <span>${escapeHtml(col)}</span>
            </label>
            <div style="display:flex;gap:4px;">
              <button type="button" class="btn btn-ghost btn-sm col-rename-btn" data-col="${escapeHtml(col)}">${state.lang === "ar" ? "تسمية" : "Rename"}</button>
              <button type="button" class="btn btn-ghost btn-sm col-del-btn" style="color:var(--danger);" data-col="${escapeHtml(col)}">${state.lang === "ar" ? "حذف" : "Delete"}</button>
            </div>
          </div>
        `;
      })
      .join("");

    openModal({
      title: state.lang === "ar" ? "إدارة وإظهار/إخفاء الأعمدة" : "Manage Columns",
      bodyHtml: `<div style="display:flex;flex-direction:column;gap:8px;">${listHtml}</div>`,
      onMount: (body, close) => {
        body.querySelectorAll(".col-vis-chk").forEach((chk) => {
          chk.addEventListener("change", () => {
            if (chk.checked) st.hiddenCols.delete(chk.dataset.col);
            else st.hiddenCols.add(chk.dataset.col);
            fetchAndRenderSheetTable();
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
    if (!state.activeSheet) return;
    try {
      const data = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/analytics`);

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
        ...data.kpis.slice(0, 6).map(
          (k) => `
          <div class="kpi-card">
            <span class="kpi-label">${escapeHtml(k.column)} (${t("sumShort")})</span>
            <span class="kpi-value">${window.ExcelCharts.fmtNum(k.sum)}</span>
            <span class="kpi-sub">${t("avgShort")}: ${window.ExcelCharts.fmtNum(k.avg)} • ${window.ExcelCharts.fmtNum(k.min)} – ${window.ExcelCharts.fmtNum(k.max)}</span>
          </div>`
        ),
      ];
      $("analyticsKpis").innerHTML = kpiCards.join("");

      const tbody = $("analyticsTableBody");
      tbody.innerHTML = data.profiles
        .map((p) => {
          const topHtml = (p.top_values || [])
            .slice(0, 3)
            .map((tv) => `<span class="col-chip">${escapeHtml(tv.value)} (${tv.count})</span>`)
            .join(" ");
          return `
            <tr>
              <td><strong>${escapeHtml(p.column)}</strong></td>
              <td><span class="type-tag">${escapeHtml(t(`type_${p.type}`))}</span></td>
              <td>
                <div class="progress-wrap">
                  <div class="progress-track"><div class="progress-fill" style="width:${p.completeness_pct}%"></div></div>
                  <span>${p.completeness_pct}%</span>
                </div>
              </td>
              <td class="num-cell">${p.unique_count.toLocaleString()}</td>
              <td class="num-cell">${p.sum != null ? window.ExcelCharts.fmtNum(p.sum) : "—"}</td>
              <td class="num-cell">${p.avg != null ? window.ExcelCharts.fmtNum(p.avg) : "—"}</td>
              <td class="num-cell">${p.min != null ? `${window.ExcelCharts.fmtNum(p.min)} / ${window.ExcelCharts.fmtNum(p.max)}` : "—"}</td>
              <td><div style="display:flex;gap:4px;flex-wrap:wrap;">${topHtml || "—"}</div></td>
            </tr>
          `;
        })
        .join("");
    } catch (err) {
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

    const textCols = meta.columns.filter((c) => meta.column_types[c] !== "number");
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
    const group_by = $("pivotGroupCol").value;
    const agg = $("pivotAggOp").value;
    const value_col = agg === "count" ? null : $("pivotValueCol").value;
    if (!group_by) return;

    try {
      const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/pivot`, {
        method: "POST",
        body: { group_by, value_col, agg, limit: 20 },
      });
      state.lastPivotResult = res;

      $("pivotResultTitle").innerHTML = `<bdi>${escapeHtml(group_by)}</bdi> → <bdi>${escapeHtml(agg.toUpperCase())}</bdi>${value_col ? ` (<bdi>${escapeHtml(value_col)}</bdi>)` : ""}`;
      $("pivotTableBody").innerHTML = res.items
        .map(
          (it) => `
          <tr>
            <td><strong>${escapeHtml(it.label)}</strong></td>
            <td class="num-cell">${it.row_count.toLocaleString()}</td>
            <td class="num-cell">${window.ExcelCharts.fmtNum(it.value)}</td>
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
      showToast(err.message, "error");
    }
  }

  function renderPivotChart(res) {
    window.ExcelCharts.render($("pivotChartContainer"), {
      type: "hbar",
      items: res.items || [],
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

  // --- TAB 4: Charts Studio ---

  function setupChartControls() {
    const meta = getSheetMeta(state.activeSheet);
    if (!meta) return;

    const xSel = $("chartXSelect");
    const ySel = $("chartYSelect");
    const aggSel = $("chartAggSelect");

    const catCols = meta.columns.filter((c) => meta.column_types[c] !== "number");
    const numCols = meta.numeric_columns || [];

    xSel.innerHTML = meta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    if (meta.recommended_group_col) xSel.value = meta.recommended_group_col;
    else if (catCols.length) xSel.value = catCols[0];

    ySel.innerHTML = (numCols.length ? numCols : meta.columns)
      .map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`)
      .join("");
    if (meta.recommended_value_col) ySel.value = meta.recommended_value_col;

    if (!numCols.length) aggSel.value = "count";
    ySel.disabled = aggSel.value === "count";

    renderStudioChart();
  }

  async function renderStudioChart() {
    if (!state.activeSheet) return;
    const type = $("chartTypeSelect").value;
    const group_by = $("chartXSelect").value;
    const agg = $("chartAggSelect").value;
    const value_col = agg === "count" ? null : $("chartYSelect").value;
    if (!group_by) return;

    try {
      const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/pivot`, {
        method: "POST",
        body: { group_by, value_col, agg, limit: 15 },
      });
      $("studioChartTitle").innerHTML = `<bdi>${escapeHtml(state.activeSheet)}</bdi> — <bdi>${escapeHtml(group_by)}</bdi> (<bdi>${escapeHtml(agg.toUpperCase())}</bdi>${value_col ? `: <bdi>${escapeHtml(value_col)}</bdi>` : ""})`;
      state.activeStudioChart = window.ExcelCharts.render($("studioChartContainer"), {
        type,
        items: res.items || [],
      });
    } catch (err) {
      showToast(err.message, "error");
    }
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
      loadFromUrl($("topUrlInput").value);
    });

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
    $("msAccountBtn").addEventListener("click", openMicrosoftAccountModal);

    $("navOverviewBtn").addEventListener("click", () => {
      if (state.workbook && state.workbook.loaded) {
        renderOverview();
        switchView("overview");
      } else {
        switchView("welcome");
      }
    });

    $("addSheetSidebarBtn").addEventListener("click", () => {
      if (!state.workbook || !state.workbook.loaded) {
        showToast(state.lang === "ar" ? "حمّل ملفاً أو جرّب الملف الجاهز أولاً" : "Load a workbook first", "warn");
        return;
      }
      openCreateSheetModal();
    });
    $("overviewAddSheetBtn").addEventListener("click", openCreateSheetModal);

    const downloadFull = () => {
      if (state.browserOnlyMode && window.BrowserWorkbookEngine) {
        window.BrowserWorkbookEngine.triggerExport("xlsx", null);
      } else {
        window.location.href = "/api/export/workbook";
      }
    };
    $("exportFullWbBtn").addEventListener("click", downloadFull);
    $("overviewExportBtn").addEventListener("click", downloadFull);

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

    // Sheet Sub-tabs
    document.querySelectorAll(".tab-btn").forEach((btn) => {
      btn.addEventListener("click", () => switchSheetTab(btn.dataset.tab));
    });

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
    $("addColumnBtn").addEventListener("click", openAddColumnModal);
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
          const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/rows/delete`, {
            method: "POST",
            body: { row_ids: ids },
          });
          if (res.workbook) state.workbook = res.workbook;
          st.selectedIds.clear();
          showToast(t("deletedSuccess"));
          fetchAndRenderSheetTable();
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
      const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/undo`, { method: "POST" });
      if (res.workbook) state.workbook = res.workbook;
      fetchAndRenderSheetTable();
    });
    $("redoBtn").addEventListener("click", async () => {
      const res = await api(`/api/sheet/${encodeURIComponent(state.activeSheet)}/redo`, { method: "POST" });
      if (res.workbook) state.workbook = res.workbook;
      fetchAndRenderSheetTable();
    });

    // Dropdowns
    function wireDropdown(btnId, menuId) {
      const btn = $(btnId);
      const menu = $(menuId);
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

    // Chart Studio Controls
    ["chartTypeSelect", "chartXSelect", "chartAggSelect", "chartYSelect"].forEach((id) => {
      ["change", "input"].forEach((evt) => {
        $(id).addEventListener(evt, () => {
          $("chartYSelect").disabled = $("chartAggSelect").value === "count";
          renderStudioChart();
        });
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
                  <h4>قراءة رابط Microsoft Excel من OneDrive أو SharePoint</h4>
                  <p>افتح ملفك في Excel Online أو OneDrive ← اضغط زر <strong>مشاركة (Share)</strong> ← اجعل الصلاحية <strong>Anyone with the link (أي شخص لديه الرابط)</strong> ← انسخ الرابط والصقه في الشريط العلوي.</p>
                </div>
              </div>
              <div class="guide-step-card">
                <span class="guide-step-num">3</span>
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
                  <h4>Paste a OneDrive or SharePoint Excel Link</h4>
                  <p>In Excel Online / OneDrive, click <strong>Share</strong> → choose <strong>Anyone with the link</strong> → copy the link and paste it into the top bar.</p>
                </div>
              </div>
              <div class="guide-step-card">
                <span class="guide-step-num">3</span>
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
        if (state.view === "sheet" && state.activeTab === "charts") renderStudioChart();
        if (state.view === "sheet" && state.activeTab === "pivot" && state.lastPivotResult) {
          renderPivotChart(state.lastPivotResult);
        }
      }, 150);
    });
  }

  // --- Bootstrap ---

  async function init() {
    if (window.innerWidth <= 900) {
      $("sidebar").classList.add("collapsed");
    }
    syncSidebarBackdrop();
    applyTheme();
    applyLanguage();
    bindEvents();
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
