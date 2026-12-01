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
    if ($("lookupShortcutLabel")) $("lookupShortcutLabel").textContent = state.lang === "ar" ? "ربط Lookup" : "Smart Lookup";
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

    renderTemplatesGallery();

    if (state.workbook && state.workbook.loaded) {
      renderSidebar();
      if (state.view === "overview") renderOverview();
      if (state.view === "sheet" && state.activeSheet) {
        const meta = getSheetMeta(state.activeSheet);
        if (meta) {
          $("sheetStatsBadge").textContent = `${meta.row_count} ${t("rowsUnit")} × ${meta.col_count} ${t("colsUnit")}`;
        }
        if (state.activeTab === "data") fetchAndRenderSheetTable();
        else if (state.activeTab === "smart") renderSmartToolsTab();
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
    const chips = tpl.sheets
      .map((s) => `<span class="template-sheet-chip">${escapeHtml(s.name)}</span>`)
      .join("");
    return `
      <div class="template-card">
        <div style="display:flex;flex-direction:column;gap:8px;">
          <div class="template-card-top">
            <span class="template-icon-badge ${escapeHtml(tpl.color)}">${tpl.icon}</span>
            <div class="template-badges">
              <span class="template-cat-pill">${escapeHtml(tpl.category)}</span>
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
            ⬇ XLSX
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
          <h3>⚡ ${ar ? "جرّب العمليات المتقدمة بضغطة زر واحدة (بديل معادلات إكسل المعقدة!)" : "1-Click Smart Excel Workflows (Zero Formulas!)"}</h3>
          <span class="muted-text">${ar ? "اضغط على أي سيناريو أدناه لتنفيذه فوراً وتوليد شيت النتائج أمامك:" : "Click any workflow card below to execute it live and inspect the generated sheet:"}</span>
        </div>
      </div>
      <div class="recipes-grid">
        <button type="button" class="recipe-card" data-recipe="lookup_orders_customers">
          <span class="recipe-card-title">🔗 ${ar ? "ربط Lookup ذكي بشيت جديد" : "Smart XLOOKUP into New Sheet"}</span>
          <span class="recipe-card-desc">${ar ? "يربط شيت «الطلبات» مع «العملاء» تلقائياً عبر رمز العميل ويجلب (اسم العميل + التصنيف + رقم الهاتف) في شيت مدمج جديد!" : "Joins 'الطلبات' with 'العملاء' by Customer ID and pulls Name, Tier & Phone into a new merged sheet!"}</span>
        </button>
        <button type="button" class="recipe-card" data-recipe="reconcile_orders_bank">
          <span class="recipe-card-title">⚖️ ${ar ? "مطابقة الفواتير مع كشف البنك" : "Bank Statement Reconciliation"}</span>
          <span class="recipe-card-desc">${ar ? "يقارن «الطلبات» مع «كشف البنك للمطابقة» ويكشف تلقائياً الفواتير غير المحصلة وفروقات العمولات والمبالغ بشيت مستقل!" : "Compares Orders vs Bank Statement and flags missing invoices and exact amount discrepancies (Δ)!"}</span>
        </button>
        <button type="button" class="recipe-card" data-recipe="rollup_customer_sales">
          <span class="recipe-card-title">∑ ${ar ? "ملخص SUMIFS تلقائي للعملاء" : "Auto SUMIFS Customer Rollup"}</span>
          <span class="recipe-card-desc">${ar ? "يحسب إجمالي المبيعات المدفوعة لكل عميل من شيت «الطلبات» ويولّد شيت تقرير مبيعات العملاء بضغطة زر!" : "Calculates total paid revenue per customer from Orders into a new Customer Sales sheet!"}</span>
        </button>
        <button type="button" class="recipe-card" data-recipe="filter_vip_overdue">
          <span class="recipe-card-title">🎯 ${ar ? "استخراج شيت الفواتير المتأخرة" : "Extract Overdue Invoices Sheet"}</span>
          <span class="recipe-card-desc">${ar ? "يستخرج كل الطلبات المتأخرة أو التي تتجاوز 3,000 مرتبة تنازلياً في شيت متابعة مستقل فوراً!" : "Extracts all overdue/high-value orders sorted descending into a dedicated follow-up sheet!"}</span>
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
            <h3>📋 ${ar ? "قالب فارغ جاهز للعمل — ابدأ بإدخال بياناتك أو حمّله كملف إكسل!" : "Ready Blank Template — Start Entering Data or Download .xlsx!"}</h3>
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
    if ($("tabSmart")) $("tabSmart").classList.toggle("hidden", tabName !== "smart");
    $("tabAnalytics").classList.toggle("hidden", tabName !== "analytics");
    $("tabPivot").classList.toggle("hidden", tabName !== "pivot");
    $("tabCharts").classList.toggle("hidden", tabName !== "charts");

    if (tabName === "data") fetchAndRenderSheetTable();
    else if (tabName === "smart") renderSmartToolsTab();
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
          filter_logic: st.filterLogic || "and",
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

  function formatSmartCellHtml(rawVal, isNum) {
    if (isNum && !Number.isNaN(Number(rawVal))) {
      return escapeHtml(Number(rawVal).toLocaleString("en-US", { maximumFractionDigits: 4 }));
    }
    const s = String(rawVal ?? "").trim();
    if (!s) return "";
    const low = s.toLowerCase();
    const okSet = new Set(["مدفوعة", "متطابق", "نشط", "متوفر", "معتمد", "ممتاز", "تحصيل مطابق", "paid", "matched", "active", "in stock", "approved"]);
    const warnSet = new Set(["قيد الانتظار", "قيد المراجعة", "في إجازة", "منخفض", "ذهبي", "جيد جداً", "يحتاج متابعة", "اختلاف في القيمة", "pending", "low", "value mismatch"]);
    const errSet = new Set(["متأخرة", "ملغاة", "نفد", "غير مسجل", "overdue", "cancelled", "out of stock", "not found"]);
    const infoSet = new Set(["vip", "جديد", "فضي"]);

    if (okSet.has(low)) return `<span class="status-badge ok">${escapeHtml(s)}</span>`;
    if (warnSet.has(low)) return `<span class="status-badge warn">${escapeHtml(s)}</span>`;
    if (errSet.has(low) || low.startsWith("موجود في (") || low.startsWith("only in ")) {
      return `<span class="status-badge err">${escapeHtml(s)}</span>`;
    }
    if (infoSet.has(low)) return `<span class="status-badge info">${escapeHtml(s)}</span>`;
    return escapeHtml(s);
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
          const cellInner = formatSmartCellHtml(val, isNum);
          html += `<td class="editable-cell ${isNum ? "num-cell" : ""}" data-row-id="${row._id}" data-col="${escapeHtml(col)}" title="${escapeHtml(String(val ?? ""))}">${cellInner}</td>`;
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
          <input id="fltVal" class="input" placeholder="..." />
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
        const opSel = body.querySelector("#fltOp");
        const valWrap = body.querySelector("#fltValWrap");
        const val2Wrap = body.querySelector("#fltVal2Wrap");
        opSel.addEventListener("change", () => {
          const hideVal = opSel.value === "empty" || opSel.value === "not_empty";
          valWrap.classList.toggle("hidden", hideVal);
          val2Wrap.classList.toggle("hidden", opSel.value !== "between");
        });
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

  // --- TAB 5: Smart Lookup, Filter-to-Sheet, Compare, Rollup & Column Split/Combine ---

  function renderSmartToolsTab() {
    const panel = $("tabSmart");
    const meta = getSheetMeta(state.activeSheet);
    if (!panel || !meta || !state.workbook) return;
    const ar = state.lang === "ar";
    const allSheets = state.workbook.sheets || [];
    const otherSheets = allSheets.filter((s) => s.name !== meta.name);
    const fallbackTarget = otherSheets[0] || meta;

    const srcColsOpts = meta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    const targetSheetOpts = (otherSheets.length ? otherSheets : allSheets)
      .map((s) => `<option value="${escapeHtml(s.name)}">${escapeHtml(s.name)} (${s.row_count})</option>`)
      .join("");

    const recipesHtml = buildDemoRecipesHtml(ar);

    panel.innerHTML = `
      ${recipesHtml ? `<div id="smartTabRecipes" class="recipes-banner">${recipesHtml}</div>` : ""}

      <div class="smart-grid">
        <!-- 1) Visual VLOOKUP / XLOOKUP -->
        <div class="smart-card">
          <div class="smart-card-head">
            <div class="feature-icon emerald" style="margin:0;flex-shrink:0;">🔗</div>
            <div>
              <h3>${ar ? "الربط الذكي بين الشيتات (بديل VLOOKUP / XLOOKUP)" : "Smart Cross-Sheet Lookup (Visual XLOOKUP)"}</h3>
              <p>${ar ? "اجلب أي عدد من الأعمدة من شيت آخر إلى هذا الشيت أو أنشئ شيتاً مدمجاً جديداً بدون معادلات أو أخطاء #N/A!" : "Pull multiple columns from another sheet into a brand-new merged sheet or in-place — zero formulas or #N/A errors!"}</p>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? `عمود المطابقة في (${meta.name})` : `Match Key in (${meta.name})`}</label>
              <select id="slSourceKey" class="input">${srcColsOpts}</select>
            </div>
            <div class="form-group">
              <label>${ar ? "الشيت المرجعي للبحث فيه" : "Lookup Target Sheet"}</label>
              <select id="slTargetSheet" class="input">${targetSheetOpts}</select>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? "عمود المطابقة في الشيت المرجعي" : "Target Match Key"}</label>
              <select id="slTargetKey" class="input"></select>
            </div>
            <div class="form-group">
              <label>${ar ? "عند عدم وجود تطابق اكتب:" : "If Not Found (Fallback):"}</label>
              <input id="slFallback" class="input" value="${ar ? "غير موجود" : "Not Found"}" />
            </div>
          </div>

          <div class="form-group">
            <label>${ar ? "اختر الأعمدة المراد جلبها (يمكنك اختيار أكثر من عمود!):" : "Columns to Pull (multi-select):"}</label>
            <div id="slPullColsBox" class="check-pills-grid"></div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? "مكان وضع النتيجة" : "Output Destination"}</label>
              <select id="slMode" class="input">
                <option value="new_sheet">${ar ? "إنشاء شيت جديد مدمج (موصى به)" : "Create New Merged Sheet (Recommended)"}</option>
                <option value="in_place">${ar ? "إضافة كأعمدة في الشيت الحالي" : "Add Columns to Current Sheet"}</option>
              </select>
            </div>
            <div class="form-group" id="slNewNameWrap">
              <label>${ar ? "اسم الشيت الجديد" : "New Sheet Name"}</label>
              <input id="slNewName" class="input" />
            </div>
          </div>

          <button type="button" id="runSmartLookupBtn" class="btn btn-primary full-width">
            ⚡ ${ar ? "تنفيذ الربط الذكي وتوليد النتيجة" : "Run Smart Lookup Now"}
          </button>
        </div>

        <!-- 2) Smart Filter & Extract to New Sheet -->
        <div class="smart-card">
          <div class="smart-card-head">
            <div class="feature-icon blue" style="margin:0;flex-shrink:0;">🎯</div>
            <div>
              <h3>${ar ? "استخراج شيت مفلتر ذكي (بديل معادلة FILTER)" : "Extract Filtered Sheet (Visual FILTER)"}</h3>
              <p>${ar ? "استخرج السجلات التي تحقق شرطك مع اختيار الأعمدة والترتيب التلقائي في شيت مستقل جاهز للتصدير." : "Extract matching rows with custom columns and sorting straight into a clean standalone sheet."}</p>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? "تصفية حسب العمود" : "Filter Column"}</label>
              <select id="sfCol" class="input">${srcColsOpts}</select>
            </div>
            <div class="form-group">
              <label>${ar ? "الشرط" : "Condition"}</label>
              <select id="sfOp" class="input">
                <option value="equals">${ar ? "يساوي (=)" : "Equals (=)"}</option>
                <option value="contains">${ar ? "يحتوي على" : "Contains"}</option>
                <option value="in_list">${ar ? "ضمن قائمة (بغداد, أربيل)" : "In list (A, B)"}</option>
                <option value="gte">${ar ? "أكبر أو يساوي (≥)" : "Greater or equal (≥)"}</option>
                <option value="lte">${ar ? "أصغر أو يساوي (≤)" : "Less or equal (≤)"}</option>
                <option value="not_empty">${ar ? "غير فارغ" : "Is not empty"}</option>
              </select>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? "القيمة المطلوبة" : "Filter Value"}</label>
              <input id="sfVal" class="input" placeholder="${ar ? "مثال: مدفوعة أو بغداد, أربيل" : "e.g. Paid or VIP"}" />
            </div>
            <div class="form-group">
              <label>${ar ? "ترتيب النتيجة حسب" : "Sort Extracted Sheet By"}</label>
              <select id="sfSortCol" class="input">
                <option value="">${ar ? "بدون ترتيب إضافي" : "Keep original order"}</option>
                ${srcColsOpts}
              </select>
            </div>
          </div>

          <div class="form-group">
            <label>${ar ? "اسم الشيت المستخرج الجديد" : "New Extracted Sheet Name"}</label>
            <input id="sfNewName" class="input" value="${ar ? `مستخرج_${meta.name}` : `Extracted_${meta.name}`}" />
          </div>

          <button type="button" id="runSmartFilterSheetBtn" class="btn btn-primary full-width">
            🎯 ${ar ? "توليد الشيت المفلتر الآن" : "Create Filtered Sheet Now"}
          </button>
        </div>

        <!-- 3) Cross-Sheet Reconciliation / Diff -->
        <div class="smart-card">
          <div class="smart-card-head">
            <div class="feature-icon purple" style="margin:0;flex-shrink:0;">⚖️</div>
            <div>
              <h3>${ar ? "مقارنة شيتين وكشف الفروقات (مطابقة الحسابات)" : "Compare Two Sheets & Find Discrepancies"}</h3>
              <p>${ar ? "قارن هذا الشيت مع أي شيت آخر لكشف السجلات المفقودة واختلافات المبالغ (Δ) تلقائياً في شيت مطابقة ملون." : "Reconcile this sheet against another sheet to spot missing records and exact value differences (Δ)."}</p>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? `عمود المفتاح في (${meta.name})` : `Key in (${meta.name})`}</label>
              <select id="scKeyA" class="input">${srcColsOpts}</select>
            </div>
            <div class="form-group">
              <label>${ar ? "عمود القيمة للمقارنة (اختياري)" : "Value Column in Sheet A (optional)"}</label>
              <select id="scValA" class="input">
                <option value="">${ar ? "مقارنة وجود المفتاح فقط" : "Key presence only"}</option>
                ${srcColsOpts}
              </select>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? "الشيت الثاني للمقارنة معه" : "Second Sheet (Sheet B)"}</label>
              <select id="scSheetB" class="input">${targetSheetOpts}</select>
            </div>
            <div class="form-group">
              <label>${ar ? "عمود المفتاح في الشيت الثاني" : "Key in Sheet B"}</label>
              <select id="scKeyB" class="input"></select>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? "عمود القيمة في الشيت الثاني" : "Value Column in Sheet B"}</label>
              <select id="scValB" class="input"></select>
            </div>
            <div class="form-group" style="justify-content:center;">
              <label class="check-pill" style="margin-top:18px;">
                <input type="checkbox" id="scOnlyDiff" checked />
                <span>${ar ? "إظهار الفروقات والنواقص فقط" : "Show differences & missing only"}</span>
              </label>
            </div>
          </div>

          <button type="button" id="runCompareSheetsBtn" class="btn btn-secondary full-width">
            ⚖️ ${ar ? "فحص وتوليد شيت المطابقة والفروقات" : "Generate Reconciliation Sheet"}
          </button>
        </div>

        <!-- 4) Conditional Rollup (SUMIFS / COUNTIFS) & Split/Combine -->
        <div class="smart-card">
          <div class="smart-card-head">
            <div class="feature-icon emerald" style="margin:0;flex-shrink:0;">∑</div>
            <div>
              <h3>${ar ? "الملخص الشرطي عبر الشيتات (بديل SUMIFS / COUNTIFS)" : "Cross-Sheet Rollup (Visual SUMIFS / COUNTIFS)"}</h3>
              <p>${ar ? "احسب مجموع أو عدد سجلات مرتبطة من شيت آخر (مثلاً مجموع طلبات كل عميل) وأضفها تلقائياً!" : "Aggregate Sum, Count, or Average of matching rows from another sheet without writing SUMIFS!"}</p>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? `المفتاح هنا (${meta.name})` : `Key in (${meta.name})`}</label>
              <select id="srSourceKey" class="input">${srcColsOpts}</select>
            </div>
            <div class="form-group">
              <label>${ar ? "شيت التفاصيل للجمع منه" : "Detail Sheet to Aggregate"}</label>
              <select id="srDetailSheet" class="input">${targetSheetOpts}</select>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? "المفتاح المطابق في شيت التفاصيل" : "Matching Key in Detail Sheet"}</label>
              <select id="srDetailKey" class="input"></select>
            </div>
            <div class="form-group">
              <label>${ar ? "العملية الحسابية" : "Operation"}</label>
              <select id="srAgg" class="input">
                <option value="sum">${ar ? "المجموع (SUMIFS)" : "Sum (SUMIFS)"}</option>
                <option value="count">${ar ? "العدد (COUNTIFS)" : "Count (COUNTIFS)"}</option>
                <option value="avg">${ar ? "المتوسط (AVERAGEIFS)" : "Average (AVERAGEIFS)"}</option>
                <option value="max">${ar ? "الأعلى (MAXIFS)" : "Max (MAXIFS)"}</option>
              </select>
            </div>
          </div>

          <div class="form-grid-2">
            <div class="form-group">
              <label>${ar ? "عمود القيمة الرقمية" : "Numeric Column to Sum"}</label>
              <select id="srValCol" class="input"></select>
            </div>
            <div class="form-group">
              <label>${ar ? "اسم العمود الناتج" : "Result Column Name"}</label>
              <input id="srOutCol" class="input" placeholder="${ar ? "مثال: إجمالي الطلبات" : "e.g. Total Orders"}" />
            </div>
          </div>

          <div class="form-grid-2">
            <button type="button" id="runRollupNewSheetBtn" class="btn btn-primary btn-sm">${ar ? "توليد في شيت جديد" : "Create in New Sheet"}</button>
            <button type="button" id="runRollupInPlaceBtn" class="btn btn-secondary btn-sm">${ar ? "إضافة كعمود هنا" : "Add Column Here"}</button>
          </div>

          <div style="border-top:1px solid var(--border);padding-top:10px;margin-top:4px;display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;">
            <span class="muted-text">${ar ? "تقسيم نص عمود (Text-to-Columns) أو دمج عمودين:" : "Split or Combine Columns:"}</span>
            <button type="button" id="openSplitCombineBtn" class="btn btn-ghost btn-sm">${ar ? "تقسيم / دمج الأعمدة" : "Split / Combine"}</button>
          </div>
        </div>
      </div>
    `;

    if ($("smartTabRecipes")) bindRecipeButtons($("smartTabRecipes"));

    // --- Helper to sync dynamic target sheet columns for Lookup ---
    function syncLookupTargetCols() {
      const tgtMeta = getSheetMeta($("slTargetSheet").value) || fallbackTarget;
      const srcKey = $("slSourceKey").value;
      $("slTargetKey").innerHTML = tgtMeta.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
      if (tgtMeta.columns.includes(srcKey)) {
        $("slTargetKey").value = srcKey;
      } else {
        const shared = tgtMeta.columns.find((c) => meta.columns.includes(c));
        if (shared) {
          $("slSourceKey").value = shared;
          $("slTargetKey").value = shared;
        }
      }
      const chosenKey = $("slTargetKey").value;
      $("slPullColsBox").innerHTML = tgtMeta.columns
        .filter((c) => c !== chosenKey)
        .map(
          (c, idx) => `
          <label class="check-pill">
            <input type="checkbox" class="sl-pull-chk" value="${escapeHtml(c)}" ${idx < 3 ? "checked" : ""} />
            <span>${escapeHtml(c)}</span>
          </label>`
        )
        .join("") || `<span class="muted-text">—</span>`;
      $("slNewName").value = `${meta.name} + ${tgtMeta.name}`.slice(0, 28);
    }

    $("slTargetSheet").addEventListener("change", syncLookupTargetCols);
    $("slSourceKey").addEventListener("change", syncLookupTargetCols);
    $("slTargetKey").addEventListener("change", () => {
      const tgtMeta = getSheetMeta($("slTargetSheet").value) || fallbackTarget;
      const chosenKey = $("slTargetKey").value;
      $("slPullColsBox").innerHTML = tgtMeta.columns
        .filter((c) => c !== chosenKey)
        .map(
          (c, idx) => `
          <label class="check-pill">
            <input type="checkbox" class="sl-pull-chk" value="${escapeHtml(c)}" ${idx < 3 ? "checked" : ""} />
            <span>${escapeHtml(c)}</span>
          </label>`
        )
        .join("");
    });
    $("slMode").addEventListener("change", () => {
      $("slNewNameWrap").classList.toggle("hidden", $("slMode").value !== "new_sheet");
    });
    syncLookupTargetCols();

    $("runSmartLookupBtn").addEventListener("click", async () => {
      const pull_columns = Array.from(panel.querySelectorAll(".sl-pull-chk:checked")).map((el) => el.value);
      if (!pull_columns.length) {
        return showToast(ar ? "اختر عموداً واحداً على الأقل لجلبه" : "Select at least one column to pull", "warn");
      }
      try {
        const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/lookup`, {
          method: "POST",
          body: {
            source_key: $("slSourceKey").value,
            target_sheet: $("slTargetSheet").value,
            target_key: $("slTargetKey").value,
            pull_columns,
            not_found_value: $("slFallback").value,
            mode: $("slMode").value,
            new_sheet_name: $("slNewName").value.trim() || null,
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

    // --- Smart Filter-to-Sheet ---
    $("runSmartFilterSheetBtn").addEventListener("click", async () => {
      const col = $("sfCol").value;
      const op = $("sfOp").value;
      const val = $("sfVal").value;
      const sortCol = $("sfSortCol").value || null;
      const newName = $("sfNewName").value.trim() || `Filtered_${meta.name}`;
      try {
        const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/filter-to-sheet`, {
          method: "POST",
          body: {
            filters: [{ column: col, op, value: val }],
            filter_logic: "and",
            sort_by: sortCol,
            sort_dir: "desc",
            new_sheet_name: newName,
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

    // --- Compare Two Sheets ---
    if (meta.recommended_value_col) $("scValA").value = meta.recommended_value_col;
    const bankSheet = otherSheets.find((s) => s.name.includes("البنك") || s.name.toLowerCase().includes("bank"));
    if (bankSheet) $("scSheetB").value = bankSheet.name;

    function syncCompareTargetCols() {
      const sb = getSheetMeta($("scSheetB").value) || fallbackTarget;
      $("scKeyB").innerHTML = sb.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
      if (sb.columns.includes($("scKeyA").value)) $("scKeyB").value = $("scKeyA").value;
      $("scValB").innerHTML =
        `<option value="">${ar ? "بدون مقارنة قيمة" : "None"}</option>` +
        sb.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
      if (sb.recommended_value_col) $("scValB").value = sb.recommended_value_col;
    }
    $("scSheetB").addEventListener("change", syncCompareTargetCols);
    $("scKeyA").addEventListener("change", syncCompareTargetCols);
    syncCompareTargetCols();

    $("runCompareSheetsBtn").addEventListener("click", async () => {
      try {
        const res = await api("/api/smart/compare-sheets", {
          method: "POST",
          body: {
            sheet_a: meta.name,
            key_a: $("scKeyA").value,
            val_a: $("scValA").value || null,
            sheet_b: $("scSheetB").value,
            key_b: $("scKeyB").value,
            val_b: $("scValB").value || null,
            only_differences: $("scOnlyDiff").checked,
          },
        });
        state.workbook = res.workbook;
        showToast(
          ar
            ? `المطابقة اكتملت: ${res.exact_matches} متطابق، ${res.mismatches} اختلاف قيمة، ${res.only_in_a + res.only_in_b} غير موجود بالطرف الآخر!`
            : `Compared: ${res.exact_matches} matched, ${res.mismatches} mismatches, ${res.only_in_a + res.only_in_b} missing!`
        );
        openSheetPage(res.new_sheet_name, "data");
      } catch (err) {
        showToast(err.message, "error");
      }
    });

    // --- Conditional Rollup (SUMIFS / COUNTIFS) ---
    function syncRollupCols() {
      const det = getSheetMeta($("srDetailSheet").value) || fallbackTarget;
      $("srDetailKey").innerHTML = det.columns.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
      const shared = det.columns.find((c) => meta.columns.includes(c));
      if (shared) {
        $("srSourceKey").value = shared;
        $("srDetailKey").value = shared;
      }
      const numCols = det.numeric_columns.length ? det.numeric_columns : det.columns;
      $("srValCol").innerHTML = numCols.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
      if (det.recommended_value_col) $("srValCol").value = det.recommended_value_col;
      $("srValCol").disabled = $("srAgg").value === "count";
    }
    $("srDetailSheet").addEventListener("change", syncRollupCols);
    $("srAgg").addEventListener("change", () => {
      $("srValCol").disabled = $("srAgg").value === "count";
    });
    syncRollupCols();

    async function executeRollup(mode) {
      try {
        const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/rollup`, {
          method: "POST",
          body: {
            source_key: $("srSourceKey").value,
            detail_sheet: $("srDetailSheet").value,
            detail_key: $("srDetailKey").value,
            agg: $("srAgg").value,
            value_col: $("srAgg").value === "count" ? null : $("srValCol").value,
            result_col_name: $("srOutCol").value.trim() || null,
            mode,
          },
        });
        state.workbook = res.workbook;
        showToast(ar ? `تم حساب «${res.result_column}» بنجاح!` : `Computed '${res.result_column}'!`);
        openSheetPage(res.target_sheet_name, "data");
      } catch (err) {
        showToast(err.message, "error");
      }
    }
    $("runRollupNewSheetBtn").addEventListener("click", () => executeRollup("new_sheet"));
    $("runRollupInPlaceBtn").addEventListener("click", () => executeRollup("in_place"));

    // --- Split / Combine Columns Modal ---
    $("openSplitCombineBtn").addEventListener("click", () => {
      const colChecks = meta.columns
        .map(
          (c, i) => `
          <label class="check-pill">
            <input type="checkbox" class="comb-col-chk" value="${escapeHtml(c)}" ${i < 2 ? "checked" : ""} />
            <span>${escapeHtml(c)}</span>
          </label>`
        )
        .join("");

      openModal({
        title: ar ? "تقسيم عمود أو دمج عدة أعمدة" : "Split or Combine Columns",
        bodyHtml: `
          <div class="tool-section">
            <h4>${ar ? "1. تقسيم عمود إلى عدة أعمدة (Text to Columns)" : "1. Split Column by Delimiter"}</h4>
            <div class="form-grid-2">
              <select id="spCol" class="input">${srcColsOpts}</select>
              <input id="spDelim" class="input" value="-" placeholder="${ar ? "الفاصل مثل - أو مسافة" : "Delimiter e.g. - or space"}" />
            </div>
            <button type="button" id="runSplitBtn" class="btn btn-primary btn-sm">${ar ? "تقسيم العمود الآن" : "Split Column"}</button>
          </div>
          <div class="tool-section">
            <h4>${ar ? "2. دمج عمودين أو أكثر في عمود جديد (CONCAT)" : "2. Combine Columns"}</h4>
            <div class="check-pills-grid">${colChecks}</div>
            <div class="form-grid-2">
              <input id="cbSep" class="input" value=" - " placeholder="${ar ? "الفاصل بين القيم" : "Separator"}" />
              <input id="cbName" class="input" placeholder="${ar ? "اسم العمود المدمج الجديد" : "New column name"}" />
            </div>
            <button type="button" id="runCombineBtn" class="btn btn-secondary btn-sm">${ar ? "دمج الأعمدة المختارة" : "Combine Selected"}</button>
          </div>
        `,
        onMount: (body, close) => {
          body.querySelector("#runSplitBtn").addEventListener("click", async () => {
            try {
              const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/transform`, {
                method: "POST",
                body: { action: "split", column: body.querySelector("#spCol").value, delimiter: body.querySelector("#spDelim").value },
              });
              state.workbook = res.workbook;
              close();
              showToast(ar ? `تم إنشاء الأعمدة: ${res.added_columns.join("، ")}` : `Created: ${res.added_columns.join(", ")}`);
              openSheetPage(meta.name, "data");
            } catch (err) {
              showToast(err.message, "error");
            }
          });
          body.querySelector("#runCombineBtn").addEventListener("click", async () => {
            const cols = Array.from(body.querySelectorAll(".comb-col-chk:checked")).map((c) => c.value);
            try {
              const res = await api(`/api/sheet/${encodeURIComponent(meta.name)}/smart/transform`, {
                method: "POST",
                body: {
                  action: "combine",
                  columns: cols,
                  separator: body.querySelector("#cbSep").value,
                  new_column_name: body.querySelector("#cbName").value.trim() || null,
                },
              });
              state.workbook = res.workbook;
              close();
              showToast(ar ? `تم إنشاء العمود «${res.added_columns[0]}»` : `Created '${res.added_columns[0]}'`);
              openSheetPage(meta.name, "data");
            } catch (err) {
              showToast(err.message, "error");
            }
          });
        },
        footerButtons: [{ label: t("close"), variant: "btn-ghost", onClick: (c) => c() }],
      });
    });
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
