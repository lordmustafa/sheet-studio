/* SheetStudio Live Office.js Add-in Engine
 * Reads & writes ALL worksheets LIVE inside Microsoft Excel (Mac, Windows & Excel Online).
 * Falls back gracefully to a live interactive preview when opened in a standalone browser.
 */

(function () {
  const COLORS = [
    "#10b981", "#3b82f6", "#8b5cf6", "#f59e0b", "#ec4899",
    "#06b6d4", "#f97316", "#6366f1", "#14b8a6", "#ef4444",
  ];

  const ADDIN_DICT = {
    ar: {
      fullscreenBtn: "ملء الشاشة",
      fullscreenTip: "فتح الاستوديو الكامل بحجم الشاشة مع مزامنة حية لإكسل",
      syncTip: "مزامنة مع ملف Excel المفتوح",
      langTip: "Switch to English",
      themeTip: "تبديل المظهر",
      previewBanner: "وضع المعاينة خارج Excel — حمّل ملف الإضافة وشغّله داخل إكسل بـ 3 نقرات!",
      downloadAddinBtn: "تحميل الإضافة",
      tabData: "العمليات",
      tabDashboard: "الداشبورد",
      tabAnalytics: "الإحصائيات",
      tabPivot: "التجميع",
      tabCharts: "الرسوم",
      allSheets: "كل شيتات الملف المفتوح",
      crossAnalyticsBtn: "إحصائيات مترابطة",
      templatesBtn: "قوالب جاهزة",
      newSheetBtn: "شيت جديد",
      rowsComparison: "مقارنة السجلات بين الشيتات",
      renameSheetTip: "إعادة تسمية الشيت",
      dupSheetTip: "نسخ الشيت",
      delSheetTip: "حذف الشيت",
      searchPh: "ابحث في كل أعمدة الشيت...",
      addRowBtn: "سجل",
      pasteBtn: "لصق Excel",
      lookupBtn: "ربط Lookup",
      addColBtn: "عمود / معادلة",
      formatColBtn: "تنسيق الأعمدة",
      filterBtn: "تصفية",
      cleanBtn: "تنظيف",
      delSelBtn: "حذف المحدد",
      insertDashBtn: "إدراج الداشبورد كشيت جديد في Excel",
      openFullStudioBtn: "فتح بملء الشاشة ⛶",
      insertSummaryBtn: "إدراج تقرير الإحصائيات كشيت جديد في Excel",
      thCol: "العمود",
      thType: "النوع",
      thComp: "الاكتمال",
      thSum: "المجموع",
      thAvg: "المتوسط",
      thUniq: "الفريدة",
      lblGroupBy: "تجميع حسب",
      lblOperation: "العملية",
      optSum: "المجموع (Sum)",
      optAvg: "المتوسط (Avg)",
      optCount: "العدد (Count)",
      optMax: "الأعلى (Max)",
      optMin: "الأدنى (Min)",
      lblValCol: "عمود القيمة",
      insertPivotBtn: "إدراج جدول التجميع كشيت جديد في Excel",
      thGroup: "المجموعة",
      thRows: "السجلات",
      thVal: "القيمة",
      lblChartType: "نوع الرسم",
      optBar: "أعمدة عمودية (Bar)",
      optHBar: "أعمدة أفقية (H-Bar)",
      optLine: "خطي (Line)",
      optDonut: "حلقي (Donut)", optArea: "مساحي (Area)", optPie: "دائري (Pie)",
      optScatter: "تبعثر (Scatter)", optStackedBar: "أعمدة مكدّسة (Stacked)", optGroupedBar: "أعمدة مجمّعة (Grouped)",
      optHistogram: "مدرج تكراري (Histogram)", optFunnel: "قمعي (Funnel)", optRadar: "راداري (Radar)",
      lblXAxis: "المحور X",
      lblSeries: "السلسلة (Series)",
      lblYAxis: "المحور Y",
      insertChartBtn: "إدراج الرسم داخل Excel",
      downloadPngBtn: "تحميل PNG",
      type_text: "نص",
      type_number: "رقم",
      type_integer: "عدد صحيح",
      type_currency: "عملة",
      type_percentage: "نسبة مئوية",
      type_date: "تاريخ",
      type_datetime: "تاريخ ووقت",
      type_boolean: "منطقي",
    },
    en: {
      fullscreenBtn: "Fullscreen",
      fullscreenTip: "Open Fullscreen Studio synced live with Excel",
      syncTip: "Sync with open Excel workbook",
      langTip: "التبديل للعربية",
      themeTip: "Toggle Dark / Light Theme",
      previewBanner: "Preview Mode outside Excel — download the Add-in manifest to run inside Excel in 3 clicks!",
      downloadAddinBtn: "Download Add-in",
      tabData: "Operations",
      tabDashboard: "Dashboard",
      tabAnalytics: "Analytics",
      tabPivot: "Pivot",
      tabCharts: "Charts",
      allSheets: "All Open Workbook Sheets",
      crossAnalyticsBtn: "Cross-Sheet",
      templatesBtn: "Templates",
      newSheetBtn: "New Sheet",
      rowsComparison: "Rows Comparison Across Sheets",
      renameSheetTip: "Rename Sheet",
      dupSheetTip: "Duplicate Sheet",
      delSheetTip: "Delete Sheet",
      searchPh: "Search across all columns...",
      addRowBtn: "Row",
      pasteBtn: "Paste Excel",
      lookupBtn: "Lookup",
      addColBtn: "Col / Formula",
      formatColBtn: "Format Cols",
      filterBtn: "Filter",
      cleanBtn: "Clean",
      delSelBtn: "Delete Selected",
      insertDashBtn: "Insert Dashboard as New Excel Sheet",
      openFullStudioBtn: "Fullscreen ⛶",
      insertSummaryBtn: "Insert Analytics Summary as New Excel Sheet",
      thCol: "Column",
      thType: "Type",
      thComp: "Filled",
      thSum: "Sum",
      thAvg: "Average",
      thUniq: "Unique",
      lblGroupBy: "Group By",
      lblOperation: "Operation",
      optSum: "Sum",
      optAvg: "Average",
      optCount: "Count",
      optMax: "Max",
      optMin: "Min",
      lblValCol: "Value Column",
      insertPivotBtn: "Insert Pivot Table as New Excel Sheet",
      thGroup: "Group",
      thRows: "Rows",
      thVal: "Value",
      lblChartType: "Chart Type",
      optBar: "Vertical Bar",
      optHBar: "Horizontal Bar",
      optLine: "Line",
      optDonut: "Donut", optArea: "Area", optPie: "Pie",
      optScatter: "Scatter", optStackedBar: "Stacked Bar", optGroupedBar: "Grouped Bar",
      optHistogram: "Histogram", optFunnel: "Funnel", optRadar: "Radar",
      lblXAxis: "X-Axis",
      lblSeries: "Series",
      lblYAxis: "Y-Axis",
      insertChartBtn: "Insert Chart in Excel",
      downloadPngBtn: "Save PNG",
      type_text: "text",
      type_number: "number",
      type_integer: "integer",
      type_currency: "currency",
      type_percentage: "percentage",
      type_date: "date",
      type_datetime: "datetime",
      type_boolean: "boolean",
    },
  };

  const state = {
    isExcelHost: false,
    isPreviewData: false,
    lang: localStorage.getItem("ep_lang") || "ar",
    theme: localStorage.getItem("ep_theme") || "dark",
    sheets: [], // [{ name, columns, columnTypes, columnFormats, numericColumns, recommendedGroup, recommendedValue, headerRowIdx, startColIdx, rows: [{ _id, _excelRow, values }] }]
    activeView: "overview", // overview | sheet
    activeSheetName: null,
    activeTab: "data", // data | dashboard | analytics | pivot | charts
    sheetUi: {}, // per-sheet { search, filters, sortBy, sortDir, page, pageSize, selectedIds, dashSlicers }
    lastPivot: null,
    activeChartInst: null,
    activeDialog: null,
  };

  const $ = (id) => document.getElementById(id);

  function esc(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function msg(ar, en) {
    return state.lang === "ar" ? ar : en;
  }

  function showToast(text, type = "success", duration = 3500) {
    const el = document.createElement("div");
    el.className = `toast ${type}`;
    el.textContent = text;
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
  }

  const toNum = window.SheetFormat.parseNumber;

  function coerceVal(val) {
    if (val === null || val === undefined) return "";
    if (typeof val === "number" || typeof val === "boolean") return val;
    const s = String(val).trim();
    if (!s) return "";
    if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(s)) return Number(s);
    return s;
  }

  function colIndexToLetter(idx0) {
    let n = idx0 + 1;
    let out = "";
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  // --- Sheet Parsing & Type Inference ---

  function parseGridToSheet(name, grid, baseRow0 = 0, baseCol0 = 0) {
    const raw = (grid || []).map((r) => (Array.isArray(r) ? r : []));
    while (raw.length && raw[raw.length - 1].every((c) => c === null || c === undefined || c === "")) {
      raw.pop();
    }
    if (!raw.length) {
      return {
        name,
        columns: ["Column 1"],
        columnTypes: { "Column 1": "text" },
        numericColumns: [],
        recommendedGroup: "Column 1",
        recommendedValue: null,
        headerRowIdx: baseRow0,
        startColIdx: baseCol0,
        rows: [],
      };
    }

    // Detect header row (skip empty rows or single-cell title banners)
    const scanMax = Math.min(raw.length, 10);
    let headerRel = 0;
    let bestScore = -1e9;
    for (let i = 0; i < scanMax; i++) {
      const nonEmpty = raw[i].filter((c) => c !== null && c !== undefined && String(c).trim() !== "");
      if (!nonEmpty.length) continue;
      const strCnt = nonEmpty.filter((c) => typeof c === "string" && toNum(c) === null).length;
      let score = nonEmpty.length * 2 + strCnt * 1.5 - i * 0.25;
      if (nonEmpty.length === 1 && i + 1 < scanMax) {
        const nextCnt = raw[i + 1].filter((c) => c !== null && c !== undefined && String(c).trim() !== "").length;
        if (nextCnt > 1) score -= 5;
      }
      if (score > bestScore) {
        bestScore = score;
        headerRel = i;
      }
    }

    const headerRow = raw[headerRel] || [];
    const width = raw.slice(headerRel).reduce((w, r) => Math.max(w, r.length), 1);

    const seen = {};
    const columns = [];
    for (let c = 0; c < width; c++) {
      let base = headerRow[c] !== null && headerRow[c] !== undefined && String(headerRow[c]).trim() !== ""
        ? String(headerRow[c]).trim()
        : `Column ${c + 1}`;
      if (seen[base]) {
        seen[base] += 1;
        base = `${base} (${seen[base]})`;
      } else {
        seen[base] = 1;
      }
      columns.push(base);
    }

    const rows = [];
    for (let r = headerRel + 1; r < raw.length; r++) {
      const arr = raw[r];
      if (arr.every((c) => c === null || c === undefined || String(c).trim() === "")) continue;
      const values = {};
      for (let c = 0; c < columns.length; c++) {
        const v = arr[c];
        values[columns[c]] = v === null || v === undefined ? "" : v;
      }
      rows.push({
        _id: r,
        _excelRow: baseRow0 + r, // 0-based Excel row index
        values,
      });
    }

    // Infer column types
    const columnTypes = {};
    const sample = rows.slice(0, 300);
    for (const col of columns) {
      const nonEmpty = sample.map((r) => r.values[col]).filter((v) => v !== "" && v !== null && v !== undefined);
      if (!nonEmpty.length) {
        columnTypes[col] = "text";
        continue;
      }
      const numCnt = nonEmpty.filter((v) => toNum(v) !== null).length;
      const dateCnt = nonEmpty.filter((v) => /^\d{4}-\d{2}-\d{2}/.test(String(v))).length;
      if (numCnt / nonEmpty.length >= 0.8) columnTypes[col] = "number";
      else if (dateCnt / nonEmpty.length >= 0.8) columnTypes[col] = "date";
      else columnTypes[col] = "text";
    }

    const numericColumns = columns.filter((c) => columnTypes[c] === "number");
    const textCols = columns.filter((c) => columnTypes[c] !== "number");
    let recommendedGroup = textCols[0] || columns[0];
    for (const col of textCols) {
      const uniq = new Set(rows.map((r) => String(r.values[col] ?? "").trim()).filter(Boolean)).size;
      if (uniq >= 2 && uniq <= Math.min(15, Math.max(2, rows.length - 1))) {
        recommendedGroup = col;
        break;
      }
    }
    const recommendedValue = numericColumns.length ? numericColumns[numericColumns.length - 1] : null;

    return {
      name,
      columns,
      columnTypes,
      numericColumns,
      recommendedGroup,
      recommendedValue,
      headerRowIdx: baseRow0 + headerRel,
      startColIdx: baseCol0,
      rows,
    };
  }

  // --- Live Excel (Office.js) Operations ---

  // Ask Excel for a known date's serial to distinguish 1900 and 1904 workbooks.
  function readGrid(range, date1904) {
    return range.values.map((row, r) => row.map((value, c) => {
      if (typeof value !== "number") return value;
      const mask = String(range.numberFormat?.[r]?.[c] || "").split(";")[0]
        .replace(/"[^"]*"|\\.|\[[^\]]*\]|_.|\*./g, "");
      if (!/[yd]/i.test(mask) && !/m{3,}/i.test(mask)) return value;
      const display = range.text?.[r]?.[c];
      if (/^\d{4}-\d{2}-\d{2}(?: \d{2}:\d{2})?$/.test(display)) return display;
      if (!date1904 && Math.floor(value) === 60) return display || "1900-02-29";
      const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, value < 60 ? 31 : 30);
      const dt = new Date(epoch + Math.round(value * 86400000));
      if (!Number.isFinite(dt.getTime())) return display || value;
      return dt.toISOString().slice(0, /[hs]/i.test(mask) ? 16 : 10).replace("T", " ");
    }));
  }

  function isDefinitelyInsideExcelUrl() {
    const href = String((typeof window !== "undefined" && window.location && window.location.href) || "");
    if (/[?&#]_host_Info=/i.test(href) || /[?&#]et=/i.test(href)) return true;
    try {
      if (typeof Office !== "undefined" && Office.context && Office.context.host) return true;
    } catch {
      // ignore
    }
    return false;
  }

  let syncVersion = 0;
  async function syncFromExcel(keepCurrentSheet = true) {
    const version = ++syncVersion;
    setLoading(true, msg("جاري قراءة كل شيتات Excel...", "Reading all Excel sheets..."));
    try {
      if (!state.isExcelHost) {
        await loadPreviewWorkbook();
        return;
      }

      if (state.isPreviewData) {
        state.sheets = [];
        state.sheetUi = {};
        state.isPreviewData = false;
      }

      const prevFormatsBySheet = new Map(state.sheets.map((s) => [s.name, s.columnFormats || {}]));
      const parsedSheets = [];
      let excelActiveName = null;

      await Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        const active = sheets.getActiveWorksheet();
        sheets.load("items/name,items/id,items/visibility");
        active.load("name");
        await context.sync();

        excelActiveName = active.name;

        let date1904 = false;
        try {
          const canProbeDate =
            typeof Office === "undefined" ||
            !Office.context ||
            !Office.context.requirements ||
            typeof Office.context.requirements.isSetSupported !== "function" ||
            Office.context.requirements.isSetSupported("ExcelApi", "1.9");
          if (canProbeDate && context.workbook.functions && typeof context.workbook.functions.date === "function") {
            const dateProbe = context.workbook.functions.date(1904, 1, 2);
            dateProbe?.load("value");
            await context.sync();
            date1904 = dateProbe?.value === 1;
          }
        } catch {
          date1904 = false;
        }

        const visibleItems = sheets.items.filter((ws) => ws.visibility !== "VeryHidden");
        const targetItems = visibleItems.length ? visibleItems : sheets.items;
        const ranges = targetItems.map((ws) => {
          const ur = ws.getUsedRangeOrNullObject(true);
          ur.load(["isNullObject", "values", "text", "numberFormat", "rowIndex", "columnIndex"]);
          return { ws, ur };
        });
        await context.sync();

        for (const { ws, ur } of ranges) {
          const sheet = ur.isNullObject
            ? parseGridToSheet(ws.name, [])
            : parseGridToSheet(ws.name, readGrid(ur, date1904), ur.rowIndex, ur.columnIndex);
          sheet.excelId = ws.id;
          sheet.columnFormats = prevFormatsBySheet.get(ws.name) || {};
          parsedSheets.push(sheet);
        }
      });

      if (version !== syncVersion) return;
      state.sheets = parsedSheets;
      renderSheetStrip();

      if (keepCurrentSheet && state.activeView === "sheet" && state.sheets.some((s) => s.name === state.activeSheetName)) {
        openSheet(state.activeSheetName, state.activeTab, false);
      } else if (excelActiveName && state.sheets.some((s) => s.name === excelActiveName)) {
        openSheet(excelActiveName, "data", false);
      } else {
        openOverview();
      }
      broadcastSnapshotToDialog();
    } catch (err) {
      showToast(err.message || String(err), "error", 5000);
    } finally {
      if (version === syncVersion) setLoading(false);
    }
  }

  async function loadPreviewWorkbook() {
    if (state.isExcelHost || isDefinitelyInsideExcelUrl()) return;
    let loadedSheets = [];
    if (window.BrowserWorkbookEngine && window.BrowserWorkbookEngine.DEMO_SHEETS) {
      loadedSheets = window.BrowserWorkbookEngine.DEMO_SHEETS.map((d) =>
        parseGridToSheet(d.name, [d.columns, ...d.rows], 0, 0)
      );
    } else {
      const resp = await fetch("/api/workbook/load-demo", { method: "POST" });
      const wb = await resp.json();
      for (const meta of wb.sheets) {
        const q = await fetch(`/api/sheet/${encodeURIComponent(meta.name)}/query`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ page: 1, page_size: 500 }),
        });
        const qdata = await q.json();
        const grid = [meta.columns, ...qdata.rows.map((r) => meta.columns.map((c) => r.values[c]))];
        loadedSheets.push(parseGridToSheet(meta.name, grid, 0, 0));
      }
    }
    if (state.isExcelHost || isDefinitelyInsideExcelUrl()) return;
    state.isPreviewData = true;
    state.sheets = loadedSheets;
    renderSheetStrip();
    if (state.activeSheetName && state.sheets.some((s) => s.name === state.activeSheetName)) {
      openSheet(state.activeSheetName, state.activeTab, false);
    } else if (state.sheets.length) {
      openSheet(state.sheets[0].name, "data", false);
    } else {
      openOverview();
    }
  }

  const activationTickets = new Map();
  async function queueActivation(ctx, ws, knownId) {
    if (!knownId) {
      ws.load("id");
      await ctx.sync();
    }
    const id = knownId || ws.id, ticket = {};
    activationTickets.set(id, ticket);
    // Excel may suppress the event when the requested sheet was already active.
    setTimeout(() => { if (activationTickets.get(id) === ticket) activationTickets.delete(id); }, 3000);
    ws.activate();
  }

  async function activateExcelSheet(sheetName) {
    if (!state.isExcelHost) return;
    try {
      await Excel.run(async (context) => {
        await queueActivation(context, context.workbook.worksheets.getItem(sheetName), state.sheets.find(s => s.name === sheetName)?.excelId);
        await context.sync();
      });
    } catch {
      // ignore
    }
  }

  async function selectRowInExcel(sheet, row) {
    if (!state.isExcelHost) {
      showToast(msg(`السجل في الصف رقم ${row._excelRow + 1} (متاح التحديد المباشر داخل Excel)`, `Row #${row._excelRow + 1} (live jump works inside Excel)`));
      return;
    }
    try {
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.getItem(sheet.name);
        await queueActivation(context, ws, sheet.excelId);
        const rng = ws.getRangeByIndexes(row._excelRow, sheet.startColIdx, 1, sheet.columns.length);
        rng.select();
        await context.sync();
      });
    } catch (err) {
      showToast(err.message, "error");
    }
  }

  async function writeCellLive(sheet, row, colName, newVal) {
    const coerced = coerceVal(newVal);
    const colIdx = sheet.columns.indexOf(colName);
    if (colIdx < 0) return;

    if (state.isExcelHost) {
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.getItem(sheet.name);
        ws.getCell(row._excelRow, sheet.startColIdx + colIdx).values = [[coerced]];
        await context.sync();
      });
    }
    row.values[colName] = coerced;
    showToast(msg("تم التعديل في Excel مباشرة ✓", "Updated live in Excel ✓"), "success", 2000);
    renderActiveSheet();
  }

  async function updateRowLive(sheet, row, newValues) {
    const rowArr = sheet.columns.map((c) => coerceVal(newValues[c]));
    if (state.isExcelHost) {
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.getItem(sheet.name);
        const rng = ws.getRangeByIndexes(row._excelRow, sheet.startColIdx, 1, sheet.columns.length);
        rng.values = [rowArr];
        await context.sync();
      });
    }
    sheet.columns.forEach((c, i) => (row.values[c] = rowArr[i]));
    showToast(msg("تم تحديث السجل في Excel ✓", "Row updated in Excel ✓"));
    renderActiveSheet();
  }

  async function appendRowLive(sheet, newValues) {
    const rowArr = sheet.columns.map((c) => coerceVal(newValues[c]));
    const nextExcelRow = sheet.rows.length
      ? sheet.rows.reduce((max, r) => Math.max(max, r._excelRow), sheet.headerRowIdx) + 1
      : sheet.headerRowIdx + 1;

    if (state.isExcelHost) {
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.getItem(sheet.name);
        const rng = ws.getRangeByIndexes(nextExcelRow, sheet.startColIdx, 1, sheet.columns.length);
        rng.values = [rowArr];
        rng.select();
        await context.sync();
      });
      await syncFromExcel(true);
    } else {
      const vals = {};
      sheet.columns.forEach((c, i) => (vals[c] = rowArr[i]));
      sheet.rows.push({ _id: Date.now(), _excelRow: nextExcelRow, values: vals });
      renderSheetStrip();
      renderActiveSheet();
    }
    showToast(msg("تمت إضافة السجل داخل Excel ✓", "Row added directly in Excel ✓"));
  }

  async function deleteRowsLive(sheet, rowsToDelete) {
    if (!rowsToDelete.length) return;
    // Delete bottom-up so Excel row indices don't shift
    const sorted = [...rowsToDelete].sort((a, b) => b._excelRow - a._excelRow);

    if (state.isExcelHost) {
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.getItem(sheet.name);
        for (const r of sorted) {
          const rng = ws.getRangeByIndexes(r._excelRow, sheet.startColIdx, 1, sheet.columns.length);
          rng.delete(Excel.DeleteShiftDirection.up);
        }
        await context.sync();
      });
      await syncFromExcel(true);
    } else {
      const idSet = new Set(rowsToDelete.map((r) => r._id));
      sheet.rows = sheet.rows.filter((r) => !idSet.has(r._id));
      renderSheetStrip();
      renderActiveSheet();
    }
    showToast(msg(`تم حذف ${rowsToDelete.length} سجل من Excel ✓`, `Deleted ${rowsToDelete.length} row(s) ✓`));
  }

  async function addColumnLive(sheet, colName, defaultVal, formulaExpr) {
    const newColIdx = sheet.startColIdx + sheet.columns.length;
    const isFormula = Boolean(formulaExpr && formulaExpr.trim());

    // Translate `[ColName]` into native Excel A1 cell references per row!
    function toExcelFormula(excelRow0) {
      let expr = formulaExpr.trim();
      if (!expr.startsWith("=")) expr = "=" + expr;
      return expr.replace(/\[([^\]]+)\]/g, (_, name) => {
        const idx = sheet.columns.indexOf(name.trim());
        if (idx < 0) return "0";
        return `${colIndexToLetter(sheet.startColIdx + idx)}${excelRow0 + 1}`;
      });
    }

    if (state.isExcelHost) {
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.getItem(sheet.name);
        // Header cell
        const hdr = ws.getCell(sheet.headerRowIdx, newColIdx);
        hdr.values = [[colName]];
        hdr.format.font.bold = true;

        for (const r of sheet.rows) {
          const cell = ws.getCell(r._excelRow, newColIdx);
          if (isFormula) {
            cell.formulas = [[toExcelFormula(r._excelRow)]];
          } else {
            cell.values = [[coerceVal(defaultVal)]];
          }
        }
        ws.getUsedRange().format.autofitColumns();
        await context.sync();
      });
      await syncFromExcel(true);
    } else {
      sheet.columns.push(colName);
      sheet.columnTypes[colName] = isFormula ? "number" : "text";
      if (isFormula) sheet.numericColumns.push(colName);
      sheet.rows.forEach((r) => {
        r.values[colName] = isFormula ? toExcelFormula(r._excelRow) : coerceVal(defaultVal);
      });
      renderActiveSheet();
    }
    showToast(msg(`تمت إضافة العمود "${colName}" داخل Excel ✓`, `Added column "${colName}" ✓`));
  }

  async function createSheetLive(name, columns) {
    const cols = columns.length ? columns : ["Column 1", "Column 2"];
    if (state.isExcelHost) {
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.add(name);
        const rng = ws.getRangeByIndexes(0, 0, 1, cols.length);
        rng.values = [cols];
        rng.format.font.bold = true;
        rng.format.fill.color = "#1E293B";
        rng.format.font.color = "#FFFFFF";
        await queueActivation(context, ws);
        await context.sync();
      });
      await syncFromExcel(false);
      openSheet(name, "data", false);
    } else {
      state.sheets.push(parseGridToSheet(name, [cols], 0, 0));
      renderSheetStrip();
      openSheet(name, "data", false);
    }
    showToast(msg(`تم إنشاء الشيت "${name}" في Excel ✓`, `Created sheet "${name}" ✓`));
  }

  async function renameSheetLive(oldName, newName) {
    if (state.isExcelHost) {
      await Excel.run(async (context) => {
        context.workbook.worksheets.getItem(oldName).name = newName;
        await context.sync();
      });
      await syncFromExcel(false);
      openSheet(newName, state.activeTab, false);
    } else {
      const sh = getActiveSheet();
      if (sh) sh.name = newName;
      state.activeSheetName = newName;
      renderSheetStrip();
      renderActiveSheet();
    }
    showToast(msg("تمت إعادة تسمية الشيت ✓", "Sheet renamed ✓"));
  }

  async function duplicateSheetLive(sourceName) {
    if (state.isExcelHost) {
      let copiedName = null;
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.getItem(sourceName);
        const copy = ws.copy(Excel.WorksheetPositionType.after, ws);
        copy.load("name");
        await queueActivation(context, copy);
        await context.sync();
        copiedName = copy.name;
      });
      await syncFromExcel(false);
      if (copiedName) openSheet(copiedName, "data", false);
    } else {
      const src = getActiveSheet();
      const suffix = state.lang === "ar" ? "(نسخة)" : "(Copy)";
      let copyName = `${sourceName} ${suffix}`;
      let n = 2;
      while (state.sheets.some((s) => s.name === copyName)) copyName = `${sourceName} ${suffix} ${n++}`;
      const grid = [src.columns, ...src.rows.map((r) => src.columns.map((c) => r.values[c]))];
      state.sheets.push(parseGridToSheet(copyName, grid, 0, 0));
      renderSheetStrip();
      openSheet(copyName, "data", false);
    }
    showToast(msg("تم نسخ الشيت في Excel ✓", "Sheet duplicated ✓"));
  }

  async function deleteSheetLive(sheetName) {
    if (state.sheets.length <= 1) {
      showToast(msg("لا يمكن حذف آخر شيت في الملف", "Cannot delete the last sheet"), "warn");
      return;
    }
    if (state.isExcelHost) {
      await Excel.run(async (context) => {
        context.workbook.worksheets.getItem(sheetName).delete();
        await context.sync();
      });
      await syncFromExcel(false);
    } else {
      state.sheets = state.sheets.filter((s) => s.name !== sheetName);
      renderSheetStrip();
      openOverview();
    }
    showToast(msg("تم حذف الشيت ✓", "Sheet deleted ✓"));
  }

  // --- Write Analytics / Pivot / Native Chart straight into Excel! ---

  async function writeReportSheetToExcel(baseTitle, headers, dataMatrix, includeChartType = null) {
    const safeTitle = `${baseTitle}`.replace(/[\[\]:*?/\\]/g, "_").slice(0, 26);
    const uniqueName = `${safeTitle}_${Math.floor(Math.random() * 90 + 10)}`;

    if (!state.isExcelHost) {
      showToast(msg("هذه الميزة تنشئ شيتاً ورسماً بيانياً حقيقياً داخل برنامج Microsoft Excel عند تشغيل الإضافة.", "This writes a formatted report & native chart inside Microsoft Excel."), "warn", 5000);
      return;
    }

    setLoading(true, msg("جاري الكتابة داخل Excel...", "Writing to Excel..."));
    try {
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.add(uniqueName);
        const allRows = [headers, ...dataMatrix];
        const rng = ws.getRangeByIndexes(0, 0, allRows.length, headers.length);
        rng.values = allRows;

        const hdrRng = ws.getRangeByIndexes(0, 0, 1, headers.length);
        hdrRng.format.font.bold = true;
        hdrRng.format.fill.color = "#10B981";
        hdrRng.format.font.color = "#FFFFFF";
        rng.format.autofitColumns();

        if (includeChartType && dataMatrix.length > 0) {
          const chartMap = {
            bar: Excel.ChartType.columnClustered,
            hbar: Excel.ChartType.barClustered,
            line: Excel.ChartType.lineMarkers,
            donut: Excel.ChartType.doughnut,
            area: Excel.ChartType.area,
            pie: Excel.ChartType.pie,
            scatter: Excel.ChartType.xyscatter,
            stacked_bar: Excel.ChartType.columnStacked,
            grouped_bar: Excel.ChartType.columnClustered,
            histogram: Excel.ChartType.columnClustered,
            funnel: Excel.ChartType.funnel,
            radar: Excel.ChartType.radar,
          };
          const chartRange = ws.getRangeByIndexes(0, 0, allRows.length, Math.max(2, headers.length));
          const chart = ws.charts.add(chartMap[includeChartType] || Excel.ChartType.columnClustered, chartRange, Excel.ChartSeriesBy.auto);
          chart.title.text = baseTitle;
          chart.left = 340;
          chart.top = 12;
          chart.width = 460;
          chart.height = 300;
        }

        await queueActivation(context, ws);
        await context.sync();
      });
      await syncFromExcel(true);
      showToast(msg(`تم إنشاء الشيت "${uniqueName}" بنجاح داخل Excel ✓`, `Created "${uniqueName}" inside Excel ✓`));
    } catch (err) {
      showToast(err.message || String(err), "error");
    } finally {
      setLoading(false);
    }
  }

  // --- Sheet UI State Helpers ---

  function getActiveSheet() {
    return state.sheets.find((s) => s.name === state.activeSheetName) || null;
  }

  function getUi(sheetName) {
    if (!state.sheetUi[sheetName]) {
      state.sheetUi[sheetName] = {
        search: "",
        filters: [],
        sortBy: null,
        sortDir: "asc",
        page: 1,
        pageSize: 30,
        selectedIds: new Set(),
      };
    }
    return state.sheetUi[sheetName];
  }

  function computeFilteredRows(sheet, ui) {
    let rows = [...sheet.rows];
    const q = (ui.search || "").trim().toLowerCase();
    if (q) {
      rows = rows.filter((r) =>
        sheet.columns.some((c) => String(r.values[c] ?? "").toLowerCase().includes(q))
      );
    }
    for (const f of ui.filters) {
      rows = rows.filter((r) => {
        const v = r.values[f.column];
        const sVal = String(v ?? "");
        const sTarget = String(f.value ?? "");
        if (f.op === "empty") return sVal.trim() === "";
        if (f.op === "not_empty") return sVal.trim() !== "";
        if (f.op === "contains") return sVal.toLowerCase().includes(sTarget.toLowerCase());
        if (f.op === "equals") {
          const n1 = toNum(v), n2 = toNum(f.value);
          return n1 !== null && n2 !== null ? Math.abs(n1 - n2) < 1e-9 : sVal.toLowerCase() === sTarget.toLowerCase();
        }
        if (["gt", "gte", "lt", "lte"].includes(f.op)) {
          const n1 = toNum(v), n2 = toNum(f.value);
          if (n1 !== null && n2 !== null) {
            if (f.op === "gt") return n1 > n2;
            if (f.op === "gte") return n1 >= n2;
            if (f.op === "lt") return n1 < n2;
            if (f.op === "lte") return n1 <= n2;
          }
        }
        return true;
      });
    }
    if (ui.sortBy) {
      const mul = ui.sortDir === "desc" ? -1 : 1;
      rows.sort((a, b) => {
        const av = a.values[ui.sortBy];
        const bv = b.values[ui.sortBy];
        const an = toNum(av), bn = toNum(bv);
        if (an !== null && bn !== null) return (an - bn) * mul;
        return String(av ?? "").localeCompare(String(bv ?? "")) * mul;
      });
    }
    return rows;
  }

  function computePivotData(sheet, groupCol, agg, valCol) {
    const groups = new Map();
    for (const r of sheet.rows) {
      const raw = r.values[groupCol];
      const key = raw !== null && raw !== undefined && String(raw).trim() !== "" ? String(raw).trim() : "(فارغ)";
      if (!groups.has(key)) groups.set(key, { count: 0, nums: [] });
      const g = groups.get(key);
      g.count += 1;
      if (agg !== "count" && valCol) {
        const n = toNum(r.values[valCol]);
        if (n !== null) g.nums.push(n);
      }
    }
    const items = [];
    for (const [label, g] of groups.entries()) {
      let value = g.count;
      if (agg !== "count") {
        if (!g.nums.length) value = 0;
        else if (agg === "sum") value = g.nums.reduce((a, b) => a + b, 0);
        else if (agg === "avg") value = g.nums.reduce((a, b) => a + b, 0) / g.nums.length;
        else if (agg === "max") value = g.nums.reduce((m, n) => Math.max(m, n), -Infinity);
        else if (agg === "min") value = g.nums.reduce((m, n) => Math.min(m, n), Infinity);
      }
      items.push({ label, row_count: g.count, value: Number(value.toFixed(4)) });
    }
    items.sort((a, b) => b.value - a.value);
    const top = items.slice(0, 18);
    const grand = agg === "sum" || agg === "count" ? items.reduce((s, x) => s + x.value, 0) : null;
    top.forEach((it) => {
      it.share_pct = grand ? Number(((it.value / grand) * 100).toFixed(1)) : null;
    });
    return top;
  }

  // --- Rendering ---

  function renderSheetStrip() {
    const strip = $("addinSheetStrip");
    strip.innerHTML = "";

    const ovBtn = document.createElement("button");
    ovBtn.className = `sheet-pill ${state.activeView === "overview" ? "active" : ""}`;
    ovBtn.innerHTML = `<span>⊞ ${msg("الكل", "All")}</span><span class="pill-cnt">${state.sheets.length}</span>`;
    ovBtn.addEventListener("click", openOverview);
    strip.appendChild(ovBtn);

    state.sheets.forEach((s, idx) => {
      const color = COLORS[idx % COLORS.length];
      const btn = document.createElement("button");
      btn.className = `sheet-pill ${state.activeView === "sheet" && state.activeSheetName === s.name ? "active" : ""}`;
      btn.innerHTML = `<span class="sheet-dot" style="background:${color};width:7px;height:7px;"></span><span>${esc(s.name)}</span><span class="pill-cnt">${s.rows.length}</span>`;
      btn.addEventListener("click", () => openSheet(s.name, state.activeTab, true));
      strip.appendChild(btn);
    });

    const addBtn = document.createElement("button");
    addBtn.className = "sheet-pill";
    addBtn.textContent = "+";
    addBtn.title = msg("إضافة شيت جديد", "New Sheet");
    addBtn.addEventListener("click", openCreateSheetModal);
    strip.appendChild(addBtn);
  }

  function openOverview() {
    state.activeView = "overview";
    $("addinTabsNav").classList.add("hidden");
    $("addinSheetSection").classList.add("hidden");
    $("addinOverviewSection").classList.remove("hidden");
    renderSheetStrip();

    const totalRows = state.sheets.reduce((s, x) => s + x.rows.length, 0);
    const totalCols = state.sheets.reduce((s, x) => s + x.columns.length, 0);

    $("addinOverviewKpis").innerHTML = `
      <div class="kpi-card"><span class="kpi-label">${msg("عدد الشيتات", "Sheets")}</span><span class="kpi-value">${state.sheets.length}</span></div>
      <div class="kpi-card"><span class="kpi-label">${msg("إجمالي السجلات", "Total Rows")}</span><span class="kpi-value">${totalRows.toLocaleString()}</span></div>
      <div class="kpi-card"><span class="kpi-label">${msg("إجمالي الأعمدة", "Columns")}</span><span class="kpi-value">${totalCols}</span></div>
    `;

    const cards = $("addinOverviewCards");
    cards.innerHTML = "";
    state.sheets.forEach((s, idx) => {
      const color = COLORS[idx % COLORS.length];
      const div = document.createElement("div");
      div.className = "sheet-overview-card";
      div.style.padding = "10px 12px";
      div.innerHTML = `
        <div class="sheet-card-top">
          <div class="sheet-card-name" style="font-size:13.5px;">
            <span class="sheet-dot" style="background:${color}"></span>
            <span>${esc(s.name)}</span>
          </div>
          <span class="count-pill">${s.rows.length} ${msg("سجل", "rows")}</span>
        </div>
        <div class="sheet-card-cols">${s.columns.slice(0, 4).map((c) => `<span class="col-chip">${esc(c)}</span>`).join("")}</div>
      `;
      div.addEventListener("click", () => openSheet(s.name, "data", true));
      cards.appendChild(div);
    });

    setTimeout(() => {
      window.ExcelCharts.render($("addinOverviewChart"), {
        type: "bar",
        items: state.sheets.map((s) => ({ label: s.name, value: s.rows.length })),
      });
    }, 30);
  }

  function openSheet(sheetName, tab = "data", syncActivate = false) {
    state.activeView = "sheet";
    state.activeSheetName = sheetName;
    state.activeTab = tab;

    $("addinOverviewSection").classList.add("hidden");
    $("addinTabsNav").classList.remove("hidden");
    $("addinSheetSection").classList.remove("hidden");

    if (syncActivate) activateExcelSheet(sheetName);
    renderSheetStrip();
    switchTab(tab);
  }

  function switchTab(tab) {
    state.activeTab = tab;
    document.querySelectorAll(".addin-tab-btn").forEach((b) => b.classList.toggle("active", b.dataset.tab === tab));
    $("addinTabData").classList.toggle("hidden", tab !== "data");
    if ($("addinTabDashboard")) $("addinTabDashboard").classList.toggle("hidden", tab !== "dashboard");
    $("addinTabAnalytics").classList.toggle("hidden", tab !== "analytics");
    $("addinTabPivot").classList.toggle("hidden", tab !== "pivot");
    $("addinTabCharts").classList.toggle("hidden", tab !== "charts");
    renderActiveSheet();
  }

  function renderActiveSheet() {
    const sheet = getActiveSheet();
    if (!sheet) return;
    $("addinActiveSheetTitle").textContent = sheet.name;
    $("addinSheetDims").textContent = `${sheet.rows.length} × ${sheet.columns.length}`;

    if (state.activeTab === "data") renderDataTab(sheet);
    else if (state.activeTab === "dashboard") renderDashboardTab(sheet);
    else if (state.activeTab === "analytics") renderAnalyticsTab(sheet);
    else if (state.activeTab === "pivot") renderPivotTab(sheet);
    else if (state.activeTab === "charts") renderChartsTab(sheet);
  }

  function formatOp(op) {
    const m = {
      contains: msg("يحتوي", "contains"),
      equals: "=",
      gt: ">",
      gte: "≥",
      lt: "<",
      lte: "≤",
      empty: msg("فارغ", "empty"),
      not_empty: msg("غير فارغ", "not empty"),
    };
    return m[op] || op;
  }

  function formatBadgeCell(val, isNum) {
    if (isNum) return esc(Number(toNum(val)).toLocaleString("en-US", { maximumFractionDigits: 4 }));
    const s = String(val ?? "").trim();
    if (!s) return "";
    const low = s.toLowerCase();
    if (["مدفوعة", "متطابق", "نشط", "متوفر", "معتمد", "ممتاز", "تحصيل مطابق"].includes(low)) {
      return `<span class="status-badge ok">${esc(s)}</span>`;
    }
    if (["قيد الانتظار", "قيد المراجعة", "في إجازة", "منخفض", "ذهبي", "جيد جداً", "يحتاج متابعة", "اختلاف في القيمة"].includes(low)) {
      return `<span class="status-badge warn">${esc(s)}</span>`;
    }
    if (["متأخرة", "ملغاة", "نفد", "غير مسجل"].includes(low) || low.startsWith("موجود في (")) {
      return `<span class="status-badge err">${esc(s)}</span>`;
    }
    if (["vip", "جديد", "فضي"].includes(low)) {
      return `<span class="status-badge info">${esc(s)}</span>`;
    }
    return esc(s);
  }

  function renderDataTab(sheet) {
    const ui = getUi(sheet.name);
    $("addinSearchInput").value = ui.search;

    const filtered = computeFilteredRows(sheet, ui);

    // Filter chips + 1-click Save Filtered to New Sheet
    const fBar = $("addinActiveFilters");
    const fBadge = $("addinFilterBadge");
    const hasSearch = Boolean((ui.search || "").trim());
    if (ui.filters.length || hasSearch) {
      fBadge.classList.toggle("hidden", !ui.filters.length);
      fBadge.textContent = String(ui.filters.length);
      fBar.classList.remove("hidden");
      fBar.innerHTML = "";
      ui.filters.forEach((f, i) => {
        const chip = document.createElement("span");
        chip.className = "filter-chip";
        const hasVal = f.op !== "empty" && f.op !== "not_empty";
        chip.innerHTML = `<span><bdi>${esc(f.column)}</bdi> <bdi>${esc(formatOp(f.op))}</bdi>${hasVal ? ` <bdi>${esc(f.value)}</bdi>` : ""}</span><button type="button" aria-label="Remove filter">×</button>`;
        chip.querySelector("button").addEventListener("click", () => {
          ui.filters.splice(i, 1);
          ui.page = 1;
          renderDataTab(sheet);
        });
        fBar.appendChild(chip);
      });

      const extractBtn = document.createElement("button");
      extractBtn.type = "button";
      extractBtn.className = "btn btn-primary btn-sm";
      extractBtn.style.height = "25px";
      extractBtn.style.fontSize = "11px";
      extractBtn.textContent = msg("حفظ كشيت جديد ↗", "Save as Sheet ↗");
      extractBtn.addEventListener("click", () => {
        openPrompt(
          msg("استخراج النتائج في شيت Excel جديد", "Extract Filtered Rows to New Sheet"),
          msg("اسم الشيت الجديد:", "New sheet name:"),
          msg(`تصفية_${sheet.name}`, `Filtered_${sheet.name}`),
          async (newName) => {
            const matrix = filtered.map((r) => sheet.columns.map((c) => r.values[c] ?? ""));
            if (state.isExcelHost) {
              await writeReportSheetToExcel(newName, sheet.columns, matrix);
            } else {
              const grid = [sheet.columns, ...matrix];
              state.sheets.push(parseGridToSheet(newName, grid, 0, 0));
              renderSheetStrip();
              openSheet(newName, "data", false);
              showToast(msg(`تم إنشاء الشيت «${newName}» (${matrix.length} سجل)!`, `Created '${newName}' (${matrix.length} rows)!`));
            }
          }
        );
      });
      fBar.appendChild(extractBtn);
    } else {
      fBadge.classList.add("hidden");
      fBar.classList.add("hidden");
    }

    const totalPages = Math.max(1, Math.ceil(filtered.length / ui.pageSize));
    if (ui.page > totalPages) ui.page = totalPages;
    const start = (ui.page - 1) * ui.pageSize;
    const pageRows = filtered.slice(start, start + ui.pageSize);

    // Header
    const thead = $("addinThead");
    const allChecked = pageRows.length > 0 && pageRows.every((r) => ui.selectedIds.has(r._id));
    thead.innerHTML = `
      <tr>
        <th style="width:28px;text-align:center;"><input type="checkbox" id="addinSelAll" ${allChecked ? "checked" : ""} /></th>
        ${sheet.columns
          .map((c) => {
            const arrow = ui.sortBy === c ? (ui.sortDir === "asc" ? " ▲" : " ▼") : "";
            return `<th class="sortable" data-col="${esc(c)}">${esc(c)}${arrow}</th>`;
          })
          .join("")}
        <th class="addin-sticky-act" style="width:86px;text-align:center;">${msg("عمليات", "Act")}</th>
      </tr>
    `;

    thead.querySelectorAll("th.sortable").forEach((th) => {
      th.addEventListener("click", () => {
        const col = th.dataset.col;
        if (ui.sortBy === col) ui.sortDir = ui.sortDir === "asc" ? "desc" : "asc";
        else {
          ui.sortBy = col;
          ui.sortDir = "asc";
        }
        renderDataTab(sheet);
      });
    });

    const selAll = $("addinSelAll");
    if (selAll) {
      selAll.addEventListener("change", () => {
        pageRows.forEach((r) => (selAll.checked ? ui.selectedIds.add(r._id) : ui.selectedIds.delete(r._id)));
        renderDataTab(sheet);
      });
    }

    // Body
    const tbody = $("addinTbody");
    tbody.innerHTML = "";
    if (!pageRows.length) {
      if (sheet.rows.length === 0) {
        tbody.innerHTML = `
          <tr>
            <td colspan="${sheet.columns.length + 2}" style="text-align:center;padding:24px;color:var(--text-muted);">
              <div style="margin-bottom:10px;">${msg("هذا الشيت فارغ حالياً — أضف أول سجل أو الصق جدولاً من Excel", "This sheet is empty — add a row or paste from Excel")}</div>
              <div style="display:inline-flex;gap:6px;flex-wrap:wrap;justify-content:center;">
                <button type="button" id="addinEmptyAddBtn" class="btn btn-primary btn-sm">+ ${msg("سجل جديد", "Add Row")}</button>
                <button type="button" id="addinEmptyPasteBtn" class="btn btn-secondary btn-sm">${msg("لصق من Excel", "Paste Excel")}</button>
              </div>
            </td>
          </tr>`;
        tbody.querySelector("#addinEmptyAddBtn")?.addEventListener("click", () => openRowModal(sheet, null));
        tbody.querySelector("#addinEmptyPasteBtn")?.addEventListener("click", () => openAddinPasteModal(sheet));
      } else {
        tbody.innerHTML = `<tr><td colspan="${sheet.columns.length + 2}" style="text-align:center;padding:24px;color:var(--text-muted);">${msg("لا توجد نتائج مطابقة", "No matching rows")}</td></tr>`;
      }
    } else {
      pageRows.forEach((row) => {
        const tr = document.createElement("tr");
        let html = `<td style="text-align:center;"><input type="checkbox" class="r-chk" ${ui.selectedIds.has(row._id) ? "checked" : ""} /></td>`;
        sheet.columns.forEach((c) => {
          const val = row.values[c];
          const fmtSpec = sheet.columnFormats && sheet.columnFormats[c];
          const isNum = (sheet.columnTypes[c] === "number" || (fmtSpec && ["number", "integer", "currency", "percentage"].includes(fmtSpec.type))) && toNum(val) !== null;
          let cellHtml;
          if (fmtSpec && window.SheetFormat && typeof window.SheetFormat.formatCellValue === "function" && val !== "" && val !== null && val !== undefined) {
            cellHtml = esc(window.SheetFormat.formatCellValue(val, fmtSpec, state.lang));
          } else {
            cellHtml = formatBadgeCell(val, isNum);
          }
          html += `<td class="editable-cell ${isNum ? "num-cell" : ""}" data-col="${esc(c)}" title="${esc(String(val ?? ""))}">${cellHtml}</td>`;
        });
        html += `
          <td class="addin-sticky-act" style="text-align:center;">
            <div class="row-actions">
              <button class="icon-btn-sm excel-row-jump" title="${msg("تحديد في Excel", "Select in Excel")}" aria-label="Select in Excel">↗</button>
              <button class="icon-btn-sm edit-btn" title="${msg("تعديل", "Edit")}" aria-label="Edit row">✎</button>
              <button class="icon-btn-sm danger del-btn" title="${msg("حذف", "Delete")}" aria-label="Delete row">×</button>
            </div>
          </td>
        `;
        tr.innerHTML = html;

        tr.querySelector(".r-chk").addEventListener("change", (e) => {
          if (e.target.checked) ui.selectedIds.add(row._id);
          else ui.selectedIds.delete(row._id);
          updateSelectionButton(ui);
        });
        tr.querySelector(".excel-row-jump").addEventListener("click", () => selectRowInExcel(sheet, row));
        tr.querySelector(".edit-btn").addEventListener("click", () => openRowModal(sheet, row));
        tr.querySelector(".del-btn").addEventListener("click", () => deleteRowsLive(sheet, [row]));

        tr.querySelectorAll(".editable-cell").forEach((td) => {
          td.addEventListener("dblclick", () => {
            if (td.classList.contains("editing")) return;
            const col = td.dataset.col;
            const oldVal = row.values[col] ?? "";
            td.classList.add("editing");
            td.innerHTML = `<input class="inline-edit-input" value="${esc(oldVal)}" />`;
            const inp = td.querySelector("input");
            inp.focus();
            inp.select();
            let done = false;
            const commit = () => {
              if (done) return;
              done = true;
              if (String(inp.value) !== String(oldVal)) writeCellLive(sheet, row, col, inp.value);
              else renderDataTab(sheet);
            };
            inp.addEventListener("keydown", (e) => {
              if (e.key === "Enter") commit();
              if (e.key === "Escape") { done = true; renderDataTab(sheet); }
            });
            inp.addEventListener("blur", commit);
          });
        });
        tbody.appendChild(tr);
      });
    }

    // Clean Summary Strip (never overlaps scrolled rows in narrow Excel Taskpane)
    const sumBar = $("addinSummaryBar");
    if (sumBar) {
      if (sheet.numericColumns.length && filtered.length) {
        const chips = sheet.numericColumns
          .map((c) => {
            const nums = filtered.map((r) => toNum(r.values[c])).filter((n) => n !== null);
            if (!nums.length) return "";
            const s = nums.reduce((a, b) => a + b, 0);
            const avg = s / nums.length;
            return `<span class="addin-sum-chip"><strong>${esc(c)}:</strong> ${window.ExcelCharts.fmtNum(s)} <span class="muted-text">(${msg("معدل", "avg")} ${window.ExcelCharts.fmtNum(avg)})</span></span>`;
          })
          .filter(Boolean)
          .join("");
        sumBar.innerHTML = `<span>Σ</span>${chips}`;
        sumBar.classList.toggle("hidden", !chips);
      } else {
        sumBar.classList.add("hidden");
      }
    }

    $("addinTableInfo").textContent = `${filtered.length} / ${sheet.rows.length}`;
    $("addinPageInd").textContent = `${ui.page}/${totalPages}`;
    $("addinPrevBtn").disabled = ui.page <= 1;
    $("addinNextBtn").disabled = ui.page >= totalPages;
    updateSelectionButton(ui);
  }

  function updateSelectionButton(ui) {
    const btn = $("addinDeleteSelBtn");
    const cnt = ui.selectedIds.size;
    btn.classList.toggle("hidden", cnt === 0);
    $("addinSelCount").textContent = String(cnt);
  }

  function renderAnalyticsTab(sheet) {
    const total = sheet.rows.length;
    const profiles = sheet.columns.map((col) => {
      const nonEmpty = sheet.rows.map((r) => r.values[col]).filter((v) => v !== "" && v !== null && v !== undefined);
      const pct = total ? Math.round((nonEmpty.length / total) * 100) : 0;
      const uniq = new Set(nonEmpty.map((v) => String(v))).size;
      const nums = sheet.columnTypes[col] === "number" ? nonEmpty.map(toNum).filter((n) => n !== null) : [];
      const sum = nums.length ? nums.reduce((a, b) => a + b, 0) : null;
      const avg = nums.length ? sum / nums.length : null;
      return { col, type: sheet.columnTypes[col], pct, uniq, sum, avg };
    });

    const numProfiles = profiles.filter((p) => p.sum !== null);
    $("addinAnalyticsKpis").innerHTML = [
      `<div class="kpi-card"><span class="kpi-label">${msg("السجلات", "Rows")}</span><span class="kpi-value">${total.toLocaleString()}</span></div>`,
      ...numProfiles.slice(0, 5).map(
        (p) => `<div class="kpi-card"><span class="kpi-label">${esc(p.col)}</span><span class="kpi-value">${window.ExcelCharts.fmtNum(p.sum)}</span><span class="kpi-sub">avg: ${window.ExcelCharts.fmtNum(p.avg)}</span></div>`
      ),
    ].join("");

    $("addinAnalyticsBody").innerHTML = profiles
      .map(
        (p) => `
        <tr>
          <td><strong>${esc(p.col)}</strong></td>
          <td><span class="type-tag">${esc((ADDIN_DICT[state.lang] || ADDIN_DICT.ar)[`type_${p.type}`] || p.type)}</span></td>
          <td>${p.pct}%</td>
          <td class="num-cell">${p.sum !== null ? window.ExcelCharts.fmtNum(p.sum) : "—"}</td>
          <td class="num-cell">${p.avg !== null ? window.ExcelCharts.fmtNum(p.avg) : "—"}</td>
          <td class="num-cell">${p.uniq}</td>
        </tr>`
      )
      .join("");
  }

  function renderPivotTab(sheet) {
    const gSel = $("addinPivotGroup");
    const vSel = $("addinPivotVal");
    const aSel = $("addinPivotAgg");

    if (gSel.dataset.sheet !== sheet.name) {
      gSel.dataset.sheet = sheet.name;
      gSel.innerHTML = sheet.columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
      if (sheet.recommendedGroup) gSel.value = sheet.recommendedGroup;

      vSel.innerHTML = (sheet.numericColumns.length ? sheet.numericColumns : sheet.columns)
        .map((c) => `<option value="${esc(c)}">${esc(c)}</option>`)
        .join("");
      if (sheet.recommendedValue) vSel.value = sheet.recommendedValue;
      if (!sheet.numericColumns.length) aSel.value = "count";
    }
    vSel.disabled = aSel.value === "count";

    const items = computePivotData(sheet, gSel.value, aSel.value, vSel.value);
    state.lastPivot = { groupCol: gSel.value, agg: aSel.value, valCol: vSel.value, items };

    $("addinPivotBody").innerHTML = items
      .map(
        (it) => `
        <tr>
          <td><strong>${esc(it.label)}</strong></td>
          <td class="num-cell">${it.row_count}</td>
          <td class="num-cell">${window.ExcelCharts.fmtNum(it.value)}</td>
          <td class="num-cell">${it.share_pct != null ? `${it.share_pct}%` : "—"}</td>
        </tr>`
      )
      .join("");

    setTimeout(() => {
      window.ExcelCharts.render($("addinPivotChart"), { type: "hbar", items });
    }, 20);
    if (window.SheetStudioCustomSelect && $("addinTabPivot")) {
      window.SheetStudioCustomSelect.scanAndEnhance($("addinTabPivot"));
    }
  }

  function renderDashboardTab(sheet) {
    if (!window.BrowserAnalytics || typeof window.BrowserAnalytics.computeSmartDashboard !== "function") return;
    const ui = getUi(sheet.name);
    if (!ui.dashSlicers) ui.dashSlicers = {};

    const dash = window.BrowserAnalytics.computeSmartDashboard(sheet, {
      slicers: ui.dashSlicers,
      lang: state.lang,
    });

    const kpiBox = $("addinDashKpis");
    if (kpiBox) {
      kpiBox.innerHTML = (dash.kpis || [])
        .slice(0, 6)
        .map((k) => {
          const valStr = typeof k.value === "number" ? window.ExcelCharts.fmtNum(k.value) : esc(String(k.value ?? "—"));
          const sub = k.subtitle ? `<span class="kpi-sub">${esc(k.subtitle)}</span>` : "";
          return `<div class="kpi-card"><span class="kpi-label">${esc(k.label || k.title || "")}</span><span class="kpi-value">${valStr}</span>${sub}</div>`;
        })
        .join("");
    }

    const slicerBox = $("addinDashSlicers");
    if (slicerBox) {
      const catSlicers = (dash.slicers || []).slice(0, 2);
      const hasAnyActive = Object.values(ui.dashSlicers).some((arr) => Array.isArray(arr) && arr.length > 0);
      if (catSlicers.length) {
        slicerBox.classList.remove("hidden");
        slicerBox.innerHTML = `
          <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
            <strong style="font-size:12px;">${msg("فلاتر الداشبورد الذكي", "Smart Slicers")}</strong>
            ${hasAnyActive ? `<button type="button" id="addinClearSlicersBtn" class="btn btn-ghost btn-sm" style="height:24px;font-size:11px;">${msg("مسح الكل", "Reset")}</button>` : ""}
          </div>
          ${catSlicers
            .map((sl) => {
              const selected = new Set(ui.dashSlicers[sl.column] || []);
              const opts = (sl.options || [])
                .slice(0, 8)
                .map((o) => {
                  const val = String(o.value ?? o.label ?? "");
                  const active = selected.has(val);
                  return `<button type="button" class="sheet-pill addin-slicer-chip ${active ? "active" : ""}" data-slicer-col="${esc(sl.column)}" data-slicer-val="${esc(val)}" style="padding:3px 8px;font-size:11px;">${esc(val)} <span class="pill-cnt">${o.count ?? ""}</span></button>`;
                })
                .join("");
              return `<div style="display:flex;flex-direction:column;gap:4px;"><span class="muted-text" style="font-size:11px;">${esc(sl.column)}</span><div style="display:flex;flex-wrap:wrap;gap:4px;">${opts}</div></div>`;
            })
            .join("")}
        `;
        slicerBox.querySelector("#addinClearSlicersBtn")?.addEventListener("click", () => {
          ui.dashSlicers = {};
          renderDashboardTab(sheet);
        });
        slicerBox.querySelectorAll(".addin-slicer-chip").forEach((chip) => {
          chip.addEventListener("click", () => {
            const col = chip.dataset.slicerCol;
            const val = chip.dataset.slicerVal;
            const cur = new Set(ui.dashSlicers[col] || []);
            if (cur.has(val)) cur.delete(val);
            else cur.add(val);
            if (cur.size) ui.dashSlicers[col] = [...cur];
            else delete ui.dashSlicers[col];
            renderDashboardTab(sheet);
          });
        });
      } else {
        slicerBox.classList.add("hidden");
      }
    }

    const chartsBox = $("addinDashCharts");
    if (chartsBox) {
      const charts = (dash.charts || []).slice(0, 4);
      chartsBox.innerHTML = charts
        .map(
          (ch, idx) => `
          <div class="addin-card-compact">
            <h3 style="font-size:12.5px;">${esc(ch.title || `${ch.y_col || ""} / ${ch.x_col || ""}`)}</h3>
            <div id="addinDashChart_${idx}" class="addin-chart-box" style="height:220px;"></div>
          </div>`
        )
        .join("");
      setTimeout(() => {
        charts.forEach((ch, idx) => {
          const el = $(`addinDashChart_${idx}`);
          if (el) window.ExcelCharts.render(el, ch);
        });
      }, 25);
    }
    state.lastDash = dash;
  }

  function addinChart(sheet) {
    const type = $("addinChartType").value, agg = $("addinChartAgg").value;
    const x = $("addinChartX").value, y = $("addinChartY").value;
    const seriesEl = $("addinChartSeries");
    const series_col = seriesEl ? seriesEl.value : undefined;
    const spec = { type, x_col: type === "histogram" ? y : x, y_col: y, series_col, agg, limit: 18 };
    return window.BrowserAnalytics.computeSmartDashboard(sheet, { chart_specs: [spec] }).charts[0];
  }

  function renderChartsTab(sheet) {
    const xSel = $("addinChartX");
    const ySel = $("addinChartY");
    const aSel = $("addinChartAgg");
    const sSel = $("addinChartSeries");
    const sGrp = $("addinChartSeriesGroup");

    if (xSel.dataset.sheet !== sheet.name) {
      xSel.dataset.sheet = sheet.name;
      xSel.innerHTML = sheet.columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
      if (sheet.recommendedGroup) xSel.value = sheet.recommendedGroup;

      if (sSel) {
        sSel.innerHTML = sheet.columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
        const altCat = sheet.columns.find((c) => c !== xSel.value && sheet.columnTypes[c] !== "number") || sheet.columns[1] || sheet.columns[0];
        if (altCat) sSel.value = altCat;
      }

      ySel.innerHTML = (sheet.numericColumns.length ? sheet.numericColumns : sheet.columns)
        .map((c) => `<option value="${esc(c)}">${esc(c)}</option>`)
        .join("");
      if (sheet.recommendedValue) ySel.value = sheet.recommendedValue;
      if (!sheet.numericColumns.length) aSel.value = "count";
    }
    const cType = $("addinChartType").value;
    const histogram = cType === "histogram";
    const scatter = cType === "scatter";
    const multiSeries = cType === "stacked_bar" || cType === "grouped_bar";
    xSel.disabled = histogram;
    aSel.disabled = histogram || scatter;
    ySel.disabled = !histogram && !scatter && aSel.value === "count";
    if (sGrp) sGrp.classList.toggle("hidden", !multiSeries);

    const chart = addinChart(sheet);
    setTimeout(() => {
      state.activeChartInst = window.ExcelCharts.render($("addinChartCanvasBox"), chart);
    }, 20);
    if (window.SheetStudioCustomSelect && $("addinTabCharts")) {
      window.SheetStudioCustomSelect.scanAndEnhance($("addinTabCharts"));
    }
  }

  // --- Modals ---

  function openModal({ title, bodyHtml, buttons = [], onMount = null }) {
    $("modalTitle").textContent = title;
    $("modalBody").innerHTML = bodyHtml;
    const footer = $("modalFooter");
    footer.innerHTML = "";
    buttons.forEach((b) => {
      const el = document.createElement("button");
      el.className = `btn ${b.variant || "btn-ghost"} btn-sm`;
      el.textContent = b.label;
      el.type = "button";
      el.addEventListener("click", () => b.onClick(closeModal));
      footer.appendChild(el);
    });
    $("modalBackdrop").classList.remove("hidden");
    if (onMount) onMount($("modalBody"), closeModal);
    if (window.SheetStudioCustomSelect && $("modalBody")) {
      window.SheetStudioCustomSelect.scanAndEnhance($("modalBody"));
    }
  }

  function closeModal() {
    $("modalBackdrop").classList.add("hidden");
  }

  function openConfirm(title, message, onConfirm) {
    openModal({
      title,
      bodyHtml: `<p style="font-size:13.5px;line-height:1.6;">${esc(message)}</p>`,
      buttons: [
        { label: msg("إلغاء", "Cancel"), onClick: (c) => c() },
        {
          label: msg("تأكيد الحذف", "Confirm"),
          variant: "btn-danger",
          onClick: async (close) => {
            close();
            await onConfirm();
          },
        },
      ],
    });
  }

  function openPrompt(title, label, initialVal, onSubmit) {
    openModal({
      title,
      bodyHtml: `<div class="form-group"><label>${esc(label)}</label><input id="addinPromptInp" class="input" value="${esc(initialVal)}" /></div>`,
      onMount: (body, close) => {
        const inp = body.querySelector("#addinPromptInp");
        inp.focus();
        inp.select();
        inp.addEventListener("keydown", async (e) => {
          if (e.key === "Enter") {
            const v = inp.value.trim();
            if (!v) return;
            close();
            await onSubmit(v);
          }
        });
      },
      buttons: [
        { label: msg("إلغاء", "Cancel"), onClick: (c) => c() },
        {
          label: msg("حفظ", "Save"),
          variant: "btn-primary",
          onClick: async (close) => {
            const v = ($("addinPromptInp") || {}).value?.trim();
            if (!v) return;
            close();
            await onSubmit(v);
          },
        },
      ],
    });
  }

  function openRowModal(sheet, existing = null) {
    const isEdit = Boolean(existing);
    const fields = sheet.columns
      .map(
        (c, i) => `
        <div class="form-group">
          <label for="rf_${i}">${esc(c)}</label>
          <input id="rf_${i}" data-col="${esc(c)}" class="input" value="${esc(isEdit ? existing.values[c] ?? "" : "")}" />
        </div>`
      )
      .join("");

    openModal({
      title: isEdit ? msg("تعديل السجل في Excel", "Edit Excel Row") : msg("إضافة سجل جديد في Excel", "Add Row to Excel"),
      bodyHtml: `<div style="display:flex;flex-direction:column;gap:10px;">${fields}</div>`,
      buttons: [
        { label: msg("إلغاء", "Cancel"), onClick: (c) => c() },
        {
          label: msg("حفظ في Excel", "Save to Excel"),
          variant: "btn-primary",
          onClick: async (close) => {
            const values = {};
            $("modalBody").querySelectorAll("input[data-col]").forEach((inp) => (values[inp.dataset.col] = inp.value));
            close();
            if (isEdit) await updateRowLive(sheet, existing, values);
            else await appendRowLive(sheet, values);
          },
        },
      ],
    });
  }

  function openAddColModal(sheet) {
    const chips = sheet.columns
      .map((c) => `<button type="button" class="col-chip fc-chip" data-col="${esc(c)}" style="cursor:pointer;">[${esc(c)}]</button>`)
      .join("");
    openModal({
      title: msg("إضافة عمود أو معادلة Excel حقيقية", "Add Column or Native Excel Formula"),
      bodyHtml: `
        <div class="form-group">
          <label>${msg("اسم العمود", "Column Name")}</label>
          <input id="acName" class="input" placeholder="${msg("مثال: الصافي", "e.g. Net Total")}" />
        </div>
        <div class="form-group">
          <label>${msg("قيمة افتراضية (اختياري)", "Default Value (optional)")}</label>
          <input id="acDefault" class="input" />
        </div>
        <div class="tool-section">
          <h4>${msg("أو معادلة إكسل تكتب مباشرة بالخلايا", "Or Native Excel Formula")}</h4>
          <input id="acFormula" class="input" dir="ltr" placeholder="=[الكمية] * [سعر الوحدة]" />
          <div style="display:flex;flex-wrap:wrap;gap:5px;">${chips}</div>
        </div>
      `,
      onMount: (body) => {
        const f = body.querySelector("#acFormula");
        body.querySelectorAll(".fc-chip").forEach((ch) =>
          ch.addEventListener("click", () => {
            f.value += (f.value ? " " : "=") + `[${ch.dataset.col}]`;
            f.focus();
          })
        );
      },
      buttons: [
        { label: msg("إلغاء", "Cancel"), onClick: (c) => c() },
        {
          label: msg("إضافة في Excel", "Add in Excel"),
          variant: "btn-primary",
          onClick: async (close) => {
            const name = $("acName").value.trim();
            if (!name) return showToast(msg("أدخل اسم العمود", "Enter column name"), "warn");
            const def = $("acDefault").value;
            const formula = $("acFormula").value.trim();
            close();
            await addColumnLive(sheet, name, def, formula);
          },
        },
      ],
    });
  }

  function openFilterModal(sheet) {
    const ui = getUi(sheet.name);
    openModal({
      title: msg("تصفية الشيت", "Filter Sheet"),
      bodyHtml: `
        <div class="form-group"><label>${msg("العمود", "Column")}</label><select id="afCol" class="input">${sheet.columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join("")}</select></div>
        <div class="form-group"><label>${msg("الشرط", "Condition")}</label>
          <select id="afOp" class="input">
            <option value="contains">${msg("يحتوي على", "Contains")}</option>
            <option value="equals">${msg("يساوي (=)", "Equals")}</option>
            <option value="gt">${msg("أكبر من (>)", "Greater than")}</option>
            <option value="gte">${msg("أكبر أو يساوي (≥)", "Greater or equal")}</option>
            <option value="lt">${msg("أصغر من (<)", "Less than")}</option>
            <option value="empty">${msg("فارغ", "Empty")}</option>
            <option value="not_empty">${msg("غير فارغ", "Not empty")}</option>
          </select>
        </div>
        <div class="form-group"><label>${msg("القيمة", "Value")}</label><input id="afVal" class="input" /></div>
      `,
      buttons: [
        { label: msg("إلغاء", "Cancel"), onClick: (c) => c() },
        {
          label: msg("مسح الفلاتر", "Clear All"),
          onClick: (close) => {
            ui.filters = [];
            ui.page = 1;
            close();
            renderDataTab(sheet);
          },
        },
        {
          label: msg("تطبيق", "Apply"),
          variant: "btn-primary",
          onClick: (close) => {
            ui.filters.push({ column: $("afCol").value, op: $("afOp").value, value: $("afVal").value });
            ui.page = 1;
            close();
            renderDataTab(sheet);
          },
        },
      ],
    });
  }

  // Queue only changed cells so unrelated formulas and native dates survive cleaning.
  async function cleanCells(sheet, columns, transform) {
    const changes = [];
    for (const row of sheet.rows) {
      for (const col of columns) {
        const old = row.values[col], value = transform(old);
        if (value !== old) changes.push({ row, col, value });
      }
    }
    if (!changes.length) return 0;
    if (state.isExcelHost) {
      await Excel.run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem(sheet.name);
        const offsets = new Map(sheet.columns.map((c, i) => [c, i + sheet.startColIdx]));
        for (const { row, col, value } of changes) ws.getCell(row._excelRow, offsets.get(col)).values = [[value]];
        await ctx.sync();
      });
    }
    for (const { row, col, value } of changes) row.values[col] = value;
    renderActiveSheet();
    return changes.length;
  }

  function openCleanModal(sheet) {
    const colOpts = sheet.columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
    openModal({
      title: msg("أدوات تنظيف مباشرة على شيت Excel", "Live Excel Cleaning Tools"),
      bodyHtml: `
        <div class="tool-section">
          <h4>${msg("1. بحث واستبدال مباشر", "1. Live Find & Replace")}</h4>
          <input id="clFind" class="input" placeholder="${msg("ابحث عن...", "Find...")}" />
          <input id="clRep" class="input" placeholder="${msg("استبدل بـ...", "Replace with...")}" />
          <label><input id="clMatchCase" type="checkbox" /> ${msg("مطابقة حالة الأحرف", "Match case")}</label>
          <button id="clRunFR" type="button" class="btn btn-primary btn-sm">${msg("تنفيذ الاستبدال في Excel", "Replace in Excel")}</button>
        </div>
        <div class="tool-section">
          <h4>${msg("2. ملء الخلايا الفارغة", "2. Fill Empty Cells")}</h4>
          <select id="clFillCol" class="input">${colOpts}</select>
          <input id="clFillVal" class="input" placeholder="${msg("القيمة البديلة...", "Fill value...")}" />
          <button id="clRunFill" type="button" class="btn btn-secondary btn-sm">${msg("ملء الفارغ", "Fill Empty")}</button>
        </div>
        <div class="tool-section">
          <h4>${msg("3. تنظيف سريع", "3. Quick Cleanup")}</h4>
          <button id="clTrim" type="button" class="btn btn-secondary btn-sm">${msg("تنظيف المسافات الزائدة", "Trim Extra Spaces")}</button>
          <button id="clDedupe" type="button" class="btn btn-secondary btn-sm">${msg("حذف الصفوف المكررة", "Remove Duplicate Rows")}</button>
        </div>
      `,
      onMount: (body, close) => {
        body.querySelector("#clRunFR").addEventListener("click", async () => {
          const find = body.querySelector("#clFind").value;
          const rep = body.querySelector("#clRep").value;
          if (!find) return;
          const rx = new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), body.querySelector("#clMatchCase").checked ? "g" : "gi");
          try {
            const changed = await cleanCells(sheet, sheet.columns, old => {
              const text = String(old ?? ""), result = text.replace(rx, () => rep);
              return result === text ? old : coerceVal(result);
            });
            close();
            showToast(msg(`تم استبدال ${changed} خلية ✓`, `Replaced ${changed} cell(s) ✓`));
          } catch (err) { showToast(err.message, "error"); }
        });

        body.querySelector("#clRunFill").addEventListener("click", async () => {
          const col = body.querySelector("#clFillCol").value, value = coerceVal(body.querySelector("#clFillVal").value);
          try {
            const changed = await cleanCells(sheet, [col], old => old == null || old === "" ? value : old);
            close();
            showToast(msg(`تم ملء ${changed} خلية ✓`, `Filled ${changed} cell(s) ✓`));
          } catch (err) { showToast(err.message, "error"); }
        });

        body.querySelector("#clTrim").addEventListener("click", async () => {
          try {
            const changed = await cleanCells(sheet, sheet.columns, old => typeof old === "string" ? old.replace(/\s+/g, " ").trim() : old);
            close();
            showToast(msg(`تم تنظيف ${changed} خلية ✓`, `Trimmed ${changed} cell(s) ✓`));
          } catch (err) { showToast(err.message, "error"); }
        });

        body.querySelector("#clDedupe").addEventListener("click", async () => {
          const seen = new Set();
          const dups = [];
          for (const r of sheet.rows) {
            const key = JSON.stringify(sheet.columns.map(c => String(r.values[c] ?? "").trim().toLowerCase()));
            if (seen.has(key)) dups.push(r);
            else seen.add(key);
          }
          close();
          if (!dups.length) showToast(msg("لا توجد صفوف مكررة", "No duplicate rows found"));
          else await deleteRowsLive(sheet, dups);
        });
      },
      buttons: [{ label: msg("إغلاق", "Close"), onClick: (c) => c() }],
    });
  }

  function openAddinLookupModal(sheet) {
    const others = state.sheets.filter((s) => s.name !== sheet.name);
    const targets = others.length ? others : state.sheets;
    const srcOpts = sheet.columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
    const tgtSheetOpts = targets.map((s) => `<option value="${esc(s.name)}">${esc(s.name)} (${s.rows.length})</option>`).join("");

    openModal({
      title: msg("ربط Lookup ذكي في شيت Excel جديد", "Smart Cross-Sheet Lookup into New Sheet"),
      bodyHtml: `
        <div class="form-group">
          <label>${msg(`عمود المفتاح في (${esc(sheet.name)})`, `Match Key in (${esc(sheet.name)})`)}</label>
          <select id="alSrcKey" class="input">${srcOpts}</select>
        </div>
        <div class="form-group">
          <label>${msg("الشيت المرجعي للبحث فيه", "Lookup Target Sheet")}</label>
          <select id="alTgtSheet" class="input">${tgtSheetOpts}</select>
        </div>
        <div class="form-group">
          <label>${msg("عمود المطابقة في الشيت المرجعي", "Target Match Key")}</label>
          <select id="alTgtKey" class="input"></select>
        </div>
        <div class="form-group">
          <label>${msg("الأعمدة المراد جلبها:", "Columns to Pull:")}</label>
          <div id="alPullBox" class="check-pills-grid"></div>
        </div>
        <div class="form-group">
          <label>${msg("اسم الشيت المدمج الجديد", "New Merged Sheet Name")}</label>
          <input id="alNewName" class="input" />
        </div>
      `,
      onMount: (body) => {
        function syncTgt() {
          const tgt = state.sheets.find((s) => s.name === body.querySelector("#alTgtSheet").value) || targets[0];
          const kSel = body.querySelector("#alTgtKey");
          kSel.innerHTML = tgt.columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
          const shared = tgt.columns.find((c) => sheet.columns.includes(c));
          if (shared) {
            body.querySelector("#alSrcKey").value = shared;
            kSel.value = shared;
          }
          const chosen = kSel.value;
          body.querySelector("#alPullBox").innerHTML = tgt.columns
            .filter((c) => c !== chosen)
            .map(
              (c, i) => `<label class="check-pill"><input type="checkbox" class="al-chk" value="${esc(c)}" ${i < 3 ? "checked" : ""} /><span>${esc(c)}</span></label>`
            )
            .join("");
          body.querySelector("#alNewName").value = `${sheet.name}_${tgt.name}`.slice(0, 26);
        }
        body.querySelector("#alTgtSheet").addEventListener("change", syncTgt);
        syncTgt();
      },
      buttons: [
        { label: msg("إلغاء", "Cancel"), onClick: (c) => c() },
        {
          label: msg("تنفيذ الربط بشيت جديد", "Create Merged Sheet"),
          variant: "btn-primary",
          onClick: async (close) => {
            const srcKey = $("alSrcKey").value;
            const tgt = state.sheets.find((s) => s.name === $("alTgtSheet").value);
            const tgtKey = $("alTgtKey").value;
            const pullCols = Array.from($("modalBody").querySelectorAll(".al-chk:checked")).map((c) => c.value);
            const outName = ($("alNewName").value || `${sheet.name}_Lookup`).trim();
            if (!tgt || !pullCols.length) return showToast(msg("اختر عموداً واحداً على الأقل", "Select at least 1 column"), "warn");

            const lmap = new Map();
            tgt.rows.forEach((r) => {
              const k = String(r.values[tgtKey] ?? "").trim().toLowerCase();
              if (k && !lmap.has(k)) lmap.set(k, r.values);
            });
            const existing = new Set(sheet.columns);
            const outPullNames = pullCols.map((c) => (existing.has(c) ? `${c} (${tgt.name})` : c));
            const headers = [...sheet.columns, ...outPullNames];
            let matched = 0;
            const matrix = sheet.rows.map((r) => {
              const k = String(r.values[srcKey] ?? "").trim().toLowerCase();
              const hit = lmap.get(k);
              if (hit) matched += 1;
              return [
                ...sheet.columns.map((c) => r.values[c] ?? ""),
                ...pullCols.map((c) => (hit ? hit[c] ?? "" : msg("غير موجود", "Not Found"))),
              ];
            });
            close();
            if (state.isExcelHost) {
              await writeReportSheetToExcel(outName, headers, matrix);
            } else {
              state.sheets.push(parseGridToSheet(outName, [headers, ...matrix], 0, 0));
              renderSheetStrip();
              openSheet(outName, "data", false);
              showToast(msg(`تم إنشاء «${outName}» ومطابقة ${matched} سجل!`, `Created '${outName}' (${matched} matched)!`));
            }
          },
        },
      ],
    });
  }

  function openCreateSheetModal() {
    openModal({
      title: msg("إنشاء شيت جديد في Excel", "Create New Excel Sheet"),
      bodyHtml: `
        <div class="form-group"><label>${msg("اسم الشيت", "Sheet Name")}</label><input id="csName" class="input" placeholder="${msg("مثال: الطلبات", "e.g. Orders")}" /></div>
        <div class="form-group"><label>${msg("الأعمدة (مفصولة بفاصلة)", "Columns (comma separated)")}</label><input id="csCols" class="input" placeholder="${msg("الاسم, التاريخ, المبلغ", "Name, Date, Amount")}" /></div>
      `,
      buttons: [
        { label: msg("إلغاء", "Cancel"), onClick: (c) => c() },
        {
          label: msg("إنشاء", "Create"),
          variant: "btn-primary",
          onClick: async (close) => {
            const name = $("csName").value.trim();
            const cols = $("csCols").value.split(/[,،]/).map((s) => s.trim()).filter(Boolean);
            if (!name) return;
            close();
            await createSheetLive(name, cols);
          },
        },
      ],
    });
  }

  function openAddinPasteModal(sheet, initialText = "") {
    const parser = window.ExcelPasteUI;
    if (!parser) return;
    const ar = state.lang === "ar";
    const existingCols = [...sheet.columns];

    const pState = {
      rawText: initialText || "",
      grid: [],
      hasHeader: true,
      userToggledHeader: false,
      replaceExisting: false,
      mappings: [],
    };

    function recompute(resetMaps = true) {
      pState.grid = parser.parseClipboardGrid(pState.rawText);
      if (!pState.userToggledHeader) {
        pState.hasHeader = parser.autoDetectHasHeader(pState.grid, existingCols);
      }
      if (resetMaps) {
        pState.mappings = parser.buildInitialMappings(pState.grid, pState.hasHeader, existingCols, ar);
      }
    }
    recompute(true);

    const sampleCols = existingCols.slice(0, 2);
    const extraCol = ar ? "ملاحظات" : "Notes";
    const sampleTsv = [
      [...sampleCols, extraCol].join("\t"),
      [...sampleCols.map((_, i) => (i === 0 ? "X-101" : "1500")), ar ? "منسوخ من إكسل" : "From Excel"].join("\t"),
      [...sampleCols.map((_, i) => (i === 0 ? "X-102" : "2750")), ar ? "سطر ثاني" : "Second row"].join("\t"),
    ].join("\n");

    openModal({
      title: msg(`لصق سجلات وحقول من Excel ← ${sheet.name}`, `Paste Rows & Columns → ${sheet.name}`),
      bodyHtml: `
        <div class="ep-paste-studio">
          <div style="display:flex;gap:6px;flex-wrap:wrap;justify-content:space-between;align-items:center;">
            <span class="muted-text" style="font-size:11.5px;">${msg("انسخ جدولاً من Excel ثم الصقه هنا (Ctrl+V):", "Copy cells from Excel and paste below (Ctrl+V):")}</span>
            <div style="display:flex;gap:5px;">
              <button type="button" id="apClipBtn" class="btn btn-secondary btn-sm" style="height:27px;font-size:11px;">${msg("لصق تلقائي", "Read Clipboard")}</button>
              <button type="button" id="apSampleBtn" class="btn btn-ghost btn-sm" style="height:27px;font-size:11px;">${msg("مثال", "Sample")}</button>
            </div>
          </div>
          <textarea id="apRawText" class="input ep-paste-textarea" rows="3" placeholder="${esc(msg("اضغط هنا ثم Ctrl+V للصق السطور والأعمدة...", "Click here and press Ctrl+V..."))}">${esc(pState.rawText)}</textarea>
          <div style="display:flex;flex-wrap:wrap;gap:8px;justify-content:space-between;align-items:center;">
            <label class="ep-check-option" style="font-size:12px;">
              <input type="checkbox" id="apHasHeader" ${pState.hasHeader ? "checked" : ""} />
              <span>${msg("الصف الأول عناوين حقول", "First row has headers")}</span>
            </label>
            <label class="ep-check-option" style="font-size:12px;">
              <input type="checkbox" id="apReplaceChk" />
              <span>${msg("استبدال السطور الحالية", "Replace current rows")}</span>
            </label>
          </div>
          <div id="apPreviewBox" class="ep-preview-section"></div>
        </div>
      `,
      onMount: (body) => {
        const ta = body.querySelector("#apRawText");
        const chk = body.querySelector("#apHasHeader");
        const repChk = body.querySelector("#apReplaceChk");
        const prev = body.querySelector("#apPreviewBox");

        function renderPreview() {
          if (!pState.grid.length) {
            prev.innerHTML = `<div class="ep-empty-preview" style="padding:14px;">${msg("بانتظار لصق البيانات للمعاينة ومطابقة الحقول...", "Paste cells above to preview & map columns...")}</div>`;
            return;
          }
          const dataRows = pState.hasHeader ? pState.grid.slice(1) : pState.grid;
          const colCount = pState.grid[0].length;
          const matchedCnt = pState.mappings.filter((m) => m.mode === "existing").length;
          const newCnt = pState.mappings.filter((m) => m.mode === "new" && String(m.newName || "").trim()).length;

          const ths = [];
          for (let j = 0; j < colCount; j++) {
            const m = pState.mappings[j] || { mode: "new", targetCol: "", newName: `Col ${j + 1}` };
            const srcLbl = pState.hasHeader ? pState.grid[0][j] || `Col ${j + 1}` : `#${j + 1}`;
            const exOpts = existingCols
              .map((ec) => `<option value="existing:${esc(ec)}" ${m.mode === "existing" && m.targetCol === ec ? "selected" : ""}>↳ ${esc(ec)}</option>`)
              .join("");
            ths.push(`
              <th class="ep-map-th ${m.mode === "skip" ? "is-skipped" : ""}" style="min-width:145px;padding:7px;">
                <div class="ep-map-th-top">
                  <span class="ep-src-col-name">${esc(srcLbl)}</span>
                  <span class="ep-col-badge ${m.mode === "new" ? "new" : m.mode === "existing" ? "match" : "skip"}">${
                    m.mode === "new" ? "+ " + msg("جديد", "New") : m.mode === "existing" ? "✓" : "—"
                  }</span>
                </div>
                <select class="select-sm ap-col-sel" data-idx="${j}">
                  <option value="__new__" ${m.mode === "new" ? "selected" : ""}>+ ${msg("حقل جديد", "New Column")}</option>
                  ${exOpts}
                  <option value="__skip__" ${m.mode === "skip" ? "selected" : ""}>— ${msg("تجاهل", "Skip")} —</option>
                </select>
                ${
                  m.mode === "new"
                    ? `<input type="text" class="input ep-new-col-input ap-new-name" data-new-idx="${j}" value="${esc(m.newName)}" />`
                    : ""
                }
              </th>
            `);
          }

          const rowsHtml = dataRows.slice(0, 5).map(
            (r) => `<tr>${r.map((c, idx) => `<td class="${pState.mappings[idx]?.mode === "skip" ? "ep-cell-skipped" : ""}">${esc(c)}</td>`).join("")}</tr>`
          ).join("");

          prev.innerHTML = `
            <div class="ep-stats-strip">
              <span class="ep-stat-chip accent">${msg(`السطور: ${dataRows.length}`, `Rows: ${dataRows.length}`)}</span>
              <span class="ep-stat-chip">${msg(`مطابق: ${matchedCnt}`, `Matched: ${matchedCnt}`)}</span>
              ${newCnt ? `<span class="ep-stat-chip new">+ ${msg(`حقول جديدة: ${newCnt}`, `New: ${newCnt}`)}</span>` : ""}
            </div>
            <div class="table-scroll ep-preview-table-wrap" style="max-height:185px;">
              <table class="data-table ep-preview-table">
                <thead><tr>${ths.join("")}</tr></thead>
                <tbody>${rowsHtml}</tbody>
              </table>
            </div>
          `;
          if (window.SheetStudioCustomSelect) window.SheetStudioCustomSelect.scanAndEnhance(prev);

          prev.querySelectorAll(".ap-col-sel").forEach((sel) => {
            sel.addEventListener("change", () => {
              const idx = Number(sel.dataset.idx);
              const v = sel.value;
              const cur = pState.mappings[idx];
              if (v === "__new__") { cur.mode = "new"; cur.targetCol = ""; }
              else if (v === "__skip__") { cur.mode = "skip"; cur.targetCol = ""; }
              else if (v.startsWith("existing:")) { cur.mode = "existing"; cur.targetCol = v.slice(9); }
              renderPreview();
            });
          });
          prev.querySelectorAll(".ap-new-name").forEach((inp) => {
            inp.addEventListener("input", () => {
              const idx = Number(inp.dataset.newIdx);
              if (pState.mappings[idx]) pState.mappings[idx].newName = inp.value;
            });
          });
        }

        ta.addEventListener("input", () => {
          pState.rawText = ta.value;
          recompute(true);
          chk.checked = pState.hasHeader;
          renderPreview();
        });
        chk.addEventListener("change", () => {
          pState.userToggledHeader = true;
          pState.hasHeader = chk.checked;
          pState.mappings = parser.buildInitialMappings(pState.grid, pState.hasHeader, existingCols, ar);
          renderPreview();
        });
        repChk.addEventListener("change", () => {
          pState.replaceExisting = repChk.checked;
        });
        body.querySelector("#apClipBtn").addEventListener("click", async () => {
          if (navigator.clipboard && typeof navigator.clipboard.readText === "function") {
            try {
              const txt = await navigator.clipboard.readText();
              if (txt && txt.trim()) {
                ta.value = txt;
                pState.rawText = txt;
                pState.userToggledHeader = false;
                recompute(true);
                chk.checked = pState.hasHeader;
                renderPreview();
                return;
              }
            } catch {
              // fall back to Ctrl+V focus
            }
          }
          ta.focus();
        });
        body.querySelector("#apSampleBtn").addEventListener("click", () => {
          ta.value = sampleTsv;
          pState.rawText = sampleTsv;
          pState.userToggledHeader = false;
          recompute(true);
          chk.checked = pState.hasHeader;
          renderPreview();
        });

        renderPreview();
        if (!pState.rawText) setTimeout(() => ta.focus(), 40);
      },
      buttons: [
        { label: msg("إلغاء", "Cancel"), onClick: (c) => c() },
        {
          label: msg("إدراج البيانات", "Import Data"),
          variant: "btn-primary",
          onClick: async (close) => {
            const dataRows = pState.hasHeader ? pState.grid.slice(1) : pState.grid;
            if (!dataRows.length) {
              showToast(msg("لا توجد سطور لإدراجها", "No data rows to import"), "warn");
              return;
            }
            const finalCols = [...existingCols];
            const taken = new Set(finalCols);
            const colTargets = pState.mappings.map((m, i) => {
              if (m.mode === "skip") return null;
              if (m.mode === "existing" && m.targetCol) return m.targetCol;
              let base = String(m.newName || "").trim() || `Col ${i + 1}`;
              if (existingCols.includes(base)) return base;
              let u = base, k = 2;
              while (taken.has(u)) u = `${base} (${k++})`;
              taken.add(u);
              finalCols.push(u);
              return u;
            });
            if (colTargets.every((c) => c === null)) {
              showToast(msg("اختر حقلاً واحداً على الأقل", "Map at least one column"), "warn");
              return;
            }
            const addedColCount = finalCols.length - existingCols.length;
            const matrix = dataRows.map((cells) => {
              const rowObj = {};
              colTargets.forEach((colName, idx) => {
                if (!colName) return;
                rowObj[colName] = coerceVal(cells[idx] ?? "");
              });
              return finalCols.map((c) => rowObj[c] ?? "");
            });

            close();
            if (state.isExcelHost) {
              setLoading(true, msg("جاري كتابة البيانات في Excel...", "Writing rows to Excel..."));
              try {
                await Excel.run(async (context) => {
                  const ws = context.workbook.worksheets.getItem(sheet.name);
                  if (addedColCount > 0) {
                    const hdrRange = ws.getRangeByIndexes(sheet.headerRowIdx, sheet.startColIdx, 1, finalCols.length);
                    hdrRange.values = [finalCols];
                    hdrRange.format.font.bold = true;
                  }
                  if (pState.replaceExisting && sheet.rows.length > 0) {
                    const firstDataRow = sheet.headerRowIdx + 1;
                    const lastOldRow = Math.max(...sheet.rows.map((r) => r._excelRow));
                    ws.getRangeByIndexes(firstDataRow, sheet.startColIdx, lastOldRow - firstDataRow + 1, finalCols.length).clear(Excel.ClearApplyTo.contents);
                  }
                  const insertRow0 = !pState.replaceExisting && sheet.rows.length
                    ? Math.max(...sheet.rows.map((r) => r._excelRow)) + 1
                    : sheet.headerRowIdx + 1;
                  const outRange = ws.getRangeByIndexes(insertRow0, sheet.startColIdx, matrix.length, finalCols.length);
                  outRange.values = matrix;
                  outRange.format.autofitColumns();
                  await context.sync();
                });
                await syncFromExcel(false);
              } finally {
                setLoading(false);
              }
            } else {
              const existingMatrix = pState.replaceExisting
                ? []
                : sheet.rows.map((r) => finalCols.map((c) => r.values[c] ?? ""));
              const rebuilt = parseGridToSheet(sheet.name, [finalCols, ...existingMatrix, ...matrix], sheet.headerRowIdx, sheet.startColIdx);
              const idx = state.sheets.findIndex((s) => s.name === sheet.name);
              if (idx >= 0) state.sheets[idx] = rebuilt;
              renderSheetStrip();
              renderActiveSheet();
            }
            showToast(msg(`تم لصق ${matrix.length} سطر بنجاح ✓`, `Imported ${matrix.length} row(s) ✓`));
          },
        },
      ],
    });
  }

  async function applyAddinTemplate(templateId) {
    const loc = state.lang === "en" ? "en" : "ar";
    const catalog = window.EXCEL_TEMPLATES_CATALOG || [];
    const tpl = catalog.find((t) => t.id === templateId);
    if (!tpl) return;
    const info = tpl[loc] || tpl.ar;

    if (state.isExcelHost) {
      setLoading(true, msg("جاري إنشاء شيتات القالب داخل Excel...", "Creating template sheets in Excel..."));
      try {
        await Excel.run(async (context) => {
          const sheetsCol = context.workbook.worksheets;
          sheetsCol.load("items/name");
          await context.sync();
          const taken = new Set(sheetsCol.items.map((w) => w.name.toLowerCase()));
          let firstWs = null;

          for (const sh of info.sheets) {
            const base = String(sh.name || "Sheet").replace(/[\[\]:*?/\\]/g, "_").slice(0, 26);
            let cand = base;
            let k = 2;
            while (taken.has(cand.toLowerCase())) {
              cand = `${base}_${k++}`;
            }
            taken.add(cand.toLowerCase());
            const ws = sheetsCol.add(cand);
            if (!firstWs) firstWs = ws;
            const rng = ws.getRangeByIndexes(0, 0, 1, sh.columns.length);
            rng.values = [sh.columns];
            rng.format.font.bold = true;
            rng.format.fill.color = "#0F766E";
            rng.format.font.color = "#FFFFFF";
            rng.format.autofitColumns();
          }
          if (firstWs) await queueActivation(context, firstWs);
          await context.sync();
        });
        await syncFromExcel(false);
        openOverview();
        showToast(msg(`تم إنشاء شيتات قالب «${info.title}» داخل Excel بنجاح ✓`, `Created '${info.title}' sheets inside Excel ✓`));
      } catch (err) {
        showToast(err.message || String(err), "error");
      } finally {
        setLoading(false);
      }
    } else {
      state.sheets = info.sheets.map((sh) => parseGridToSheet(sh.name, [sh.columns], 0, 0));
      state.sheetUi = {};
      openOverview();
      showToast(msg(`تم تجهيز قالب «${info.title}» (${info.sheets.length} شيتات فارغة)!`, `Loaded template '${info.title}' (${info.sheets.length} blank sheets)!`));
    }
  }

  function openAddinTemplatesModal() {
    const loc = state.lang === "en" ? "en" : "ar";
    const catalog = window.EXCEL_TEMPLATES_CATALOG || [];
    const cardsHtml = catalog
      .map((tpl) => {
        const info = tpl[loc] || tpl.ar;
        const chips = info.sheets.map((s) => `<span class="template-sheet-chip">${esc(s.name)}</span>`).join("");
        return `
          <div class="template-card" style="padding:12px;gap:8px;">
            <div class="template-card-top">
              <span class="template-icon-badge ${esc(tpl.color)}" style="width:32px;height:32px;font-size:16px;">${tpl.icon}</span>
              <div class="template-badges">
                <span class="template-cat-pill">${esc(info.category)}</span>
                <span class="count-pill">${info.sheets.length} ${msg("شيتات", "sheets")}</span>
              </div>
            </div>
            <div>
              <h4 style="font-size:13.5px;font-weight:800;margin-bottom:3px;">${esc(info.title)}</h4>
              <p class="muted-text" style="font-size:11.5px;line-height:1.45;">${esc(info.desc)}</p>
            </div>
            <div class="template-sheets-chips">${chips}</div>
            <div class="template-card-actions" style="padding-top:6px;">
              <button type="button" class="btn btn-primary btn-sm btn-use-tpl" data-addin-use-tpl="${esc(tpl.id)}">
                ${state.isExcelHost ? msg("إدراج الشيتات في Excel", "Insert in Excel") : msg("ابدأ الاستخدام", "Use Template")}
              </button>
              <button type="button" class="btn btn-secondary btn-sm" data-addin-dl-tpl="${esc(tpl.id)}" title="Download XLSX"><svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg> XLSX</button>
            </div>
          </div>
        `;
      })
      .join("");

    openModal({
      title: msg("قوالب إكسل فارغة جاهزة للعمل", "Ready Blank Excel Templates"),
      bodyHtml: `<div style="display:flex;flex-direction:column;gap:10px;max-height:64vh;overflow-y:auto;">${cardsHtml}</div>`,
      onMount: (body, close) => {
        body.querySelectorAll("[data-addin-use-tpl]").forEach((btn) => {
          btn.addEventListener("click", async () => {
            const id = btn.dataset.addinUseTpl;
            close();
            await applyAddinTemplate(id);
          });
        });
        body.querySelectorAll("[data-addin-dl-tpl]").forEach((btn) => {
          btn.addEventListener("click", () => {
            const id = btn.dataset.addinDlTpl;
            if (window.BrowserWorkbookEngine && window.BrowserWorkbookEngine.triggerTemplateExport) {
              window.BrowserWorkbookEngine.triggerTemplateExport(id, state.lang);
            } else {
              window.location.href = `/api/export/template/${encodeURIComponent(id)}?lang=${encodeURIComponent(state.lang)}`;
            }
          });
        });
      },
      buttons: [{ label: msg("إغلاق", "Close"), onClick: (c) => c() }],
    });
  }

  function openFormatColModal(sheet) {
    if (!window.SheetFormat) return;
    const colOpts = sheet.columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
    openModal({
      title: msg("استوديو تنسيق الأعمدة مباشرة في Excel", "Live Excel Column Formatting Studio"),
      bodyHtml: `
        <div style="display:flex;flex-direction:column;gap:10px;">
          <div class="form-group">
            <label>${msg("اختر العمود", "Column")}</label>
            <select id="afmtCol" class="input">${colOpts}</select>
          </div>
          <div class="form-group">
            <label>${msg("نوع التنسيق", "Format Type")}</label>
            <select id="afmtType" class="input">
              <option value="currency">${msg("عملة (Currency)", "Currency")}</option>
              <option value="percentage">${msg("نسبة مئوية (%)", "Percentage (%)")}</option>
              <option value="number">${msg("رقم عشري (Decimal)", "Decimal Number")}</option>
              <option value="integer">${msg("عدد صحيح (Integer)", "Integer")}</option>
              <option value="date">${msg("تاريخ (Date)", "Date")}</option>
              <option value="boolean">${msg("منطقي (نعم / لا)", "Boolean (Yes / No)")}</option>
              <option value="text">${msg("نص صريح (@)", "Plain Text (@)")}</option>
            </select>
          </div>
          <div id="afmtCurrencyWrap" class="form-group">
            <label>${msg("رمز العملة", "Currency Symbol")}</label>
            <select id="afmtCurr" class="input">
              <option value="$|prefix">$ (USD)</option>
              <option value="د.ع|suffix">د.ع (IQD)</option>
              <option value="ر.س|suffix">ر.س (SAR)</option>
              <option value="د.إ|suffix">د.إ (AED)</option>
              <option value="€|prefix">€ (EUR)</option>
              <option value="£|prefix">£ (GBP)</option>
            </select>
          </div>
          <div id="afmtDecWrap" class="form-group">
            <label>${msg("المنازل العشرية", "Decimal Places")}</label>
            <select id="afmtDec" class="input">
              <option value="0">0</option>
              <option value="1">1</option>
              <option value="2" selected>2</option>
              <option value="3">3</option>
            </select>
          </div>
          <div id="afmtDateWrap" class="form-group hidden">
            <label>${msg("صيغة التاريخ", "Date Format")}</label>
            <select id="afmtDate" class="input">
              <option value="YYYY-MM-DD">YYYY-MM-DD (2026-12-31)</option>
              <option value="DD/MM/YYYY">DD/MM/YYYY (31/12/2026)</option>
              <option value="MM/DD/YYYY">MM/DD/YYYY (12/31/2026)</option>
            </select>
          </div>
          <div id="afmtPreview" class="addin-card-compact" style="font-size:12px;"></div>
        </div>
      `,
      onMount: (body) => {
        function currentSpec() {
          const type = body.querySelector("#afmtType").value;
          const [currency_symbol, currency_position] = body.querySelector("#afmtCurr").value.split("|");
          const decimals = Number(body.querySelector("#afmtDec").value);
          const date_format = body.querySelector("#afmtDate").value;
          return window.SheetFormat.normalize({
            type,
            currency_symbol,
            currency_position,
            decimals,
            thousands: true,
            date_format,
            percent_scale: "auto",
          });
        }
        function updateUi() {
          const type = body.querySelector("#afmtType").value;
          body.querySelector("#afmtCurrencyWrap").classList.toggle("hidden", type !== "currency");
          body.querySelector("#afmtDecWrap").classList.toggle("hidden", !["currency", "percentage", "number"].includes(type));
          body.querySelector("#afmtDateWrap").classList.toggle("hidden", type !== "date");
          const col = body.querySelector("#afmtCol").value;
          const spec = currentSpec();
          const prev = window.SheetFormat.previewColumnFormat(sheet.rows, col, spec, { lang: state.lang, sample_limit: 4 });
          const sampleHtml = prev.samples.length
            ? prev.samples.map((s) => `<div style="display:flex;justify-content:space-between;gap:8px;"><span class="muted-text">${esc(String(s.before))}</span><strong>← ${esc(String(s.after_display))}</strong></div>`).join("")
            : `<span class="muted-text">${msg("لا توجد قيم للمعاينة في هذا العمود", "No values in column to preview")}</span>`;
          body.querySelector("#afmtPreview").innerHTML = `
            <div style="display:flex;justify-content:space-between;align-items:center;">
              <strong>${msg("معاينة التنسيق", "Live Preview")}</strong>
              <code style="font-size:11px;color:var(--accent);">${esc(prev.excel_num_fmt)}</code>
            </div>
            ${sampleHtml}
          `;
        }
        ["#afmtCol", "#afmtType", "#afmtCurr", "#afmtDec", "#afmtDate"].forEach((sel) =>
          body.querySelector(sel).addEventListener("change", updateUi)
        );
        updateUi();
      },
      buttons: [
        { label: msg("إلغاء", "Cancel"), onClick: (c) => c() },
        {
          label: msg("تطبيق في Excel", "Apply in Excel"),
          variant: "btn-primary",
          onClick: async (close) => {
            const col = $("afmtCol").value;
            const type = $("afmtType").value;
            const [currency_symbol, currency_position] = $("afmtCurr").value.split("|");
            const decimals = Number($("afmtDec").value);
            const date_format = $("afmtDate").value;
            const spec = window.SheetFormat.normalize({
              type,
              currency_symbol,
              currency_position,
              decimals,
              thousands: true,
              date_format,
              percent_scale: "auto",
            });
            const colIdx = sheet.columns.indexOf(col);
            if (colIdx < 0) return;
            const newVals = sheet.rows.map((r) => {
              const raw = r.values[col];
              if (raw === "" || raw === null || raw === undefined) return "";
              const res = window.SheetFormat.coerceValue(raw, spec);
              return res.ok ? res.value : raw;
            });
            const displaySpec = spec.type === "percentage" ? { ...spec, percent_scale: "fraction" } : spec;
            const numFmtMask = window.SheetFormat.getExcelNumFmt(displaySpec);
            close();

            if (state.isExcelHost && sheet.rows.length > 0) {
              setLoading(true, msg("جاري تنسيق العمود في Excel...", "Formatting column in Excel..."));
              try {
                await Excel.run(async (context) => {
                  const ws = context.workbook.worksheets.getItem(sheet.name);
                  const absCol = sheet.startColIdx + colIdx;
                  for (let i = 0; i < sheet.rows.length; i++) {
                    const cell = ws.getCell(sheet.rows[i]._excelRow, absCol);
                    cell.values = [[newVals[i]]];
                    if (numFmtMask) cell.numberFormat = [[numFmtMask]];
                  }
                  ws.getUsedRange().format.autofitColumns();
                  await context.sync();
                });
              } finally {
                setLoading(false);
              }
            }
            sheet.rows.forEach((r, i) => { r.values[col] = newVals[i]; });
            sheet.columnFormats = sheet.columnFormats || {};
            sheet.columnFormats[col] = displaySpec;
            if (["currency", "percentage", "number", "integer"].includes(displaySpec.type)) {
              sheet.columnTypes[col] = "number";
              if (!sheet.numericColumns.includes(col)) sheet.numericColumns.push(col);
            }
            renderActiveSheet();
            broadcastSnapshotToDialog();
            showToast(msg(`تم تنسيق العمود «${col}» في Excel ✓`, `Formatted column '${col}' in Excel ✓`));
          },
        },
      ],
    });
  }

  function openCrossAnalyticsModal() {
    if (!window.BrowserAnalytics || typeof window.BrowserAnalytics.computeCrossAnalytics !== "function") return;
    const tempStore = {
      sheets: new Map(
        state.sheets.map((s) => [
          s.name,
          { name: s.name, columns: [...s.columns], rows: s.rows.map((r, i) => ({ _id: i + 1, values: { ...r.values } })) },
        ])
      ),
    };
    const report = window.BrowserAnalytics.computeCrossAnalytics(tempStore);
    const summary = report.workbook_summary || {};
    const rels = report.relationships || [];

    const relsHtml = rels.length
      ? rels
          .slice(0, 8)
          .map(
            (rel) => `
          <div class="addin-card-compact" style="padding:10px;gap:5px;">
            <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
              <strong style="font-size:12.5px;">${esc(rel.from_sheet || rel.source_sheet)} ↔ ${esc(rel.to_sheet || rel.target_sheet)}</strong>
              <span class="meta-pill">${Math.round((rel.match_rate ?? rel.overlap_pct ?? 0) * (rel.match_rate <= 1 ? 100 : 1))}%</span>
            </div>
            <span class="muted-text" style="font-size:11.5px;">${msg("مفتاح الربط:", "Join Key:")} <code>${esc(rel.from_col || rel.source_column)} = ${esc(rel.to_col || rel.target_column)}</code></span>
          </div>`
          )
          .join("")
      : `<div class="muted-text" style="font-size:12.5px;padding:10px 0;">${msg("افتح شيتين أو أكثر بأعمدة مشتركة لاكتشاف العلاقات تلقائياً.", "Add 2+ sheets with shared keys to detect cross-sheet joins.")}</div>`;

    openModal({
      title: msg("الإحصائيات المترابطة وجودة الملف", "Cross-Sheet Analytics & Workbook Health"),
      bodyHtml: `
        <div style="display:flex;flex-direction:column;gap:10px;">
          <div class="addin-kpi-grid">
            <div class="kpi-card"><span class="kpi-label">${msg("جودة البيانات", "Health Score")}</span><span class="kpi-value">${summary.health_score ?? 100}%</span></div>
            <div class="kpi-card"><span class="kpi-label">${msg("العلاقات المكتشفة", "Relationships")}</span><span class="kpi-value">${rels.length}</span></div>
          </div>
          <div style="display:flex;flex-direction:column;gap:6px;max-height:46vh;overflow-y:auto;">${relsHtml}</div>
        </div>
      `,
      buttons: [
        { label: msg("إغلاق", "Close"), onClick: (c) => c() },
        {
          label: msg("فتح الاستوديو الكامل بحجم الشاشة ⛶", "Open Fullscreen Studio ⛶"),
          variant: "btn-primary",
          onClick: (close) => {
            close();
            openFullscreenStudio("cross_analytics");
          },
        },
      ],
    });
  }

  // --- Fullscreen Studio Dialog (Office.context.ui.displayDialogAsync) & Two-Way Live Excel Bridge ---

  let bridgeChannel = null;
  try {
    if (typeof BroadcastChannel !== "undefined") {
      bridgeChannel = new BroadcastChannel("sheetstudio_excel_bridge");
      bridgeChannel.onmessage = (ev) => {
        if (ev && ev.data) handleDialogInboundMessage(ev.data);
      };
    }
  } catch {
    bridgeChannel = null;
  }

  if (typeof window !== "undefined" && typeof window.addEventListener === "function") {
    window.addEventListener("message", (ev) => {
      if (ev.origin && typeof window.location !== "undefined" && window.location.origin && ev.origin !== window.location.origin) return;
      if (ev.data && typeof ev.data === "object" && String(ev.data.type || "").startsWith("SS_")) {
        handleDialogInboundMessage(ev.data);
      }
    });
  }

  const inboundChunks = new Map();
  function sendToFullscreenDialog(obj) {
    const raw = JSON.stringify(obj);
    if (bridgeChannel) {
      try { bridgeChannel.postMessage(obj); } catch { /* ignore */ }
    }
    if (state.popupWin && !state.popupWin.closed) {
      try { state.popupWin.postMessage(obj, window.location.origin); } catch { /* ignore */ }
    }
    const dlg = state.activeDialog;
    if (!dlg || typeof dlg.messageChild !== "function") return;
    const CHUNK_LEN = 160000;
    if (raw.length <= CHUNK_LEN) {
      try { dlg.messageChild(raw); } catch { /* ignore */ }
      return;
    }
    const id = `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
    const total = Math.ceil(raw.length / CHUNK_LEN);
    for (let i = 0; i < total; i++) {
      try {
        dlg.messageChild(JSON.stringify({ __ssChunkId: id, idx: i, total, part: raw.slice(i * CHUNK_LEN, (i + 1) * CHUNK_LEN) }));
      } catch {
        break;
      }
    }
  }

  function buildWorkbookSnapshotPayload(initialView = null) {
    return {
      filename: state.isExcelHost ? msg("ملف Excel المفتوح", "Open Excel Workbook") : "Preview Workbook",
      activeSheetName: state.activeSheetName || (state.sheets[0] && state.sheets[0].name) || null,
      initialView,
      sheets: state.sheets.map((s) => ({
        name: s.name,
        columns: [...s.columns],
        column_formats: s.columnFormats ? JSON.parse(JSON.stringify(s.columnFormats)) : {},
        headerRowIdx: s.headerRowIdx || 0,
        startColIdx: s.startColIdx || 0,
        rows: s.rows.map((r, idx) => ({ _id: r._id || idx + 1, values: { ...r.values } })),
      })),
    };
  }

  function broadcastSnapshotToDialog(initialView = null) {
    if (!state.activeDialog && !bridgeChannel && !(state.popupWin && !state.popupWin.closed)) return;
    sendToFullscreenDialog({
      type: "SS_WORKBOOK_SNAPSHOT",
      payload: buildWorkbookSnapshotPayload(initialView),
    });
  }

  async function applySnapshotToExcel(snapshot, requestedActiveSheet = null) {
    if (!snapshot || !Array.isArray(snapshot.sheets) || !snapshot.sheets.length) return;

    if (!state.isExcelHost) {
      state.sheets = snapshot.sheets.map((s) => {
        const matrix = (s.rows || []).map((r) => s.columns.map((c) => (r.values ? r.values[c] : "") ?? ""));
        const parsed = parseGridToSheet(s.name, [s.columns, ...matrix], s.headerRowIdx || 0, s.startColIdx || 0);
        parsed.columnFormats = s.column_formats || {};
        return parsed;
      });
      renderSheetStrip();
      if (requestedActiveSheet && state.sheets.some((s) => s.name === requestedActiveSheet)) {
        openSheet(requestedActiveSheet, state.activeTab, false);
      } else {
        renderActiveSheet();
      }
      sendToFullscreenDialog({ type: "SS_SYNC_ACK", ok: true });
      return;
    }

    const prevMap = new Map(state.sheets.map((s) => [s.name, s]));
    const incomingNamesLower = new Set(snapshot.sheets.map((s) => String(s.name).toLowerCase()));

    try {
      await Excel.run(async (context) => {
        const wsCol = context.workbook.worksheets;
        wsCol.load("items/name,items/id");
        await context.sync();

        const existingByLower = new Map(wsCol.items.map((w) => [w.name.toLowerCase(), w]));

        for (const snapSheet of snapshot.sheets) {
          const prev = prevMap.get(snapSheet.name);
          const cols = snapSheet.columns && snapSheet.columns.length ? snapSheet.columns : ["Column 1"];
          const rowsMatrix = (snapSheet.rows || []).map((r) =>
            cols.map((c) => coerceVal(r && r.values ? r.values[c] : ""))
          );
          const allRows = [cols, ...rowsMatrix];
          let ws = existingByLower.get(snapSheet.name.toLowerCase());

          if (!ws) {
            ws = wsCol.add(snapSheet.name);
            existingByLower.set(snapSheet.name.toLowerCase(), ws);
            const rng = ws.getRangeByIndexes(0, 0, allRows.length, cols.length);
            rng.values = allRows;
            const hdr = ws.getRangeByIndexes(0, 0, 1, cols.length);
            hdr.format.font.bold = true;
            hdr.format.fill.color = "#0F766E";
            hdr.format.font.color = "#FFFFFF";
            if (snapSheet.column_formats && window.SheetFormat && rowsMatrix.length > 0) {
              cols.forEach((c, cIdx) => {
                const fSpec = snapSheet.column_formats[c];
                if (fSpec) {
                  const mask = window.SheetFormat.getExcelNumFmt(fSpec);
                  if (mask) {
                    ws.getRangeByIndexes(1, cIdx, rowsMatrix.length, 1).numberFormat = Array.from({ length: rowsMatrix.length }, () => [mask]);
                  }
                }
              });
            }
            rng.format.autofitColumns();
          } else {
            const prevSig = prev
              ? JSON.stringify({
                  c: prev.columns,
                  r: prev.rows.map((r) => prev.columns.map((c) => coerceVal(r.values[c]))),
                  f: prev.columnFormats || {},
                })
              : "";
            const nextSig = JSON.stringify({
              c: cols,
              r: rowsMatrix,
              f: snapSheet.column_formats || {},
            });
            if (prevSig === nextSig) continue;

            const baseRow = prev ? prev.headerRowIdx : 0;
            const baseCol = prev ? prev.startColIdx : 0;
            if (prev) {
              const oldLastRow = prev.rows.length
                ? Math.max(...prev.rows.map((r) => r._excelRow))
                : baseRow;
              const oldHeight = Math.max(1, oldLastRow - baseRow + 1);
              const oldWidth = Math.max(1, prev.columns.length);
              if (oldHeight > allRows.length || oldWidth > cols.length) {
                ws.getRangeByIndexes(baseRow, baseCol, oldHeight, oldWidth).clear(Excel.ClearApplyTo.contents);
              }
            }
            const rng = ws.getRangeByIndexes(baseRow, baseCol, allRows.length, cols.length);
            rng.values = allRows;
            ws.getRangeByIndexes(baseRow, baseCol, 1, cols.length).format.font.bold = true;
            if (snapSheet.column_formats && window.SheetFormat && rowsMatrix.length > 0) {
              cols.forEach((c, cIdx) => {
                const fSpec = snapSheet.column_formats[c];
                if (fSpec) {
                  const mask = window.SheetFormat.getExcelNumFmt(fSpec);
                  if (mask) {
                    ws.getRangeByIndexes(baseRow + 1, baseCol + cIdx, rowsMatrix.length, 1).numberFormat = Array.from(
                      { length: rowsMatrix.length },
                      () => [mask]
                    );
                  }
                }
              });
            }
            rng.format.autofitColumns();
          }
        }

        // Delete sheets that were explicitly removed in Fullscreen Studio (keep at least 1 sheet)
        let remaining = existingByLower.size;
        for (const prev of state.sheets) {
          if (remaining <= 1) break;
          if (!incomingNamesLower.has(prev.name.toLowerCase())) {
            const ws = existingByLower.get(prev.name.toLowerCase());
            if (ws) {
              ws.delete();
              remaining -= 1;
            }
          }
        }

        if (requestedActiveSheet && existingByLower.has(requestedActiveSheet.toLowerCase())) {
          await queueActivation(context, existingByLower.get(requestedActiveSheet.toLowerCase()));
        }
        await context.sync();
      });

      // Preserve updated columnFormats across resync
      const newFormats = new Map(snapshot.sheets.map((s) => [s.name, s.column_formats || {}]));
      await syncFromExcel(true);
      state.sheets.forEach((s) => {
        if (newFormats.has(s.name)) s.columnFormats = newFormats.get(s.name);
      });
      sendToFullscreenDialog({ type: "SS_SYNC_ACK", ok: true });
    } catch (err) {
      sendToFullscreenDialog({ type: "SS_SYNC_ACK", ok: false, error: err.message || String(err) });
      showToast(err.message || String(err), "error");
    }
  }

  let pendingFullscreenView = null;
  async function handleDialogInboundMessage(rawOrObj) {
    let data = rawOrObj;
    if (typeof rawOrObj === "string") {
      try {
        data = JSON.parse(rawOrObj);
      } catch {
        return;
      }
    }
    if (!data || typeof data !== "object") return;

    if (data.__ssChunkId) {
      let entry = inboundChunks.get(data.__ssChunkId);
      if (!entry) {
        entry = { total: data.total, parts: new Array(data.total), count: 0 };
        inboundChunks.set(data.__ssChunkId, entry);
      }
      if (entry.parts[data.idx] === undefined) {
        entry.parts[data.idx] = data.part;
        entry.count += 1;
      }
      if (entry.count === entry.total) {
        inboundChunks.delete(data.__ssChunkId);
        await handleDialogInboundMessage(entry.parts.join(""));
      }
      return;
    }

    if (data.type === "SS_DIALOG_READY") {
      broadcastSnapshotToDialog(pendingFullscreenView);
      pendingFullscreenView = null;
    } else if (data.type === "SS_PULL_FROM_EXCEL") {
      await syncFromExcel(true);
      broadcastSnapshotToDialog();
    } else if (data.type === "SS_APPLY_SNAPSHOT") {
      await applySnapshotToExcel(data.payload, data.activeSheetName || null);
    } else if (data.type === "SS_CLOSE_DIALOG") {
      if (state.activeDialog) {
        try { state.activeDialog.close(); } catch { /* ignore */ }
        state.activeDialog = null;
      }
      await syncFromExcel(true);
    }
  }

  function openFullscreenStudio(initialView = null) {
    pendingFullscreenView = initialView;
    const baseHref = (typeof window !== "undefined" && window.location && window.location.href) || "https://sheet-studio.m0stafa.dev/addin.html";
    const dialogUrl = new URL(
      `./index.html?excelDialog=1&lang=${encodeURIComponent(state.lang)}&theme=${encodeURIComponent(state.theme)}&v=1.2.0`,
      baseHref
    ).toString();

    if (
      state.isExcelHost &&
      typeof Office !== "undefined" &&
      Office.context &&
      Office.context.ui &&
      typeof Office.context.ui.displayDialogAsync === "function"
    ) {
      if (state.activeDialog) {
        try { state.activeDialog.close(); } catch { /* ignore */ }
        state.activeDialog = null;
      }
      const isOnline =
        (Office.PlatformType && Office.context.platform === Office.PlatformType.OfficeOnline) ||
        /officeapps\.live\.com|office\.com|sharepoint\.com|office365\.com/i.test(
          (typeof document !== "undefined" && document.referrer) || ""
        );
      Office.context.ui.displayDialogAsync(
        dialogUrl,
        { height: 90, width: 92, displayInIframe: isOnline },
        (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            showToast(
              asyncResult.error?.message || msg("تعذر فتح نافذة ملء الشاشة داخل إكسل", "Could not open fullscreen window in Excel"),
              "error"
            );
            return;
          }
          const dlg = asyncResult.value;
          state.activeDialog = dlg;
          dlg.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
            if (arg && arg.message) handleDialogInboundMessage(arg.message);
          });
          dlg.addEventHandler(Office.EventType.DialogEventReceived, () => {
            state.activeDialog = null;
          });
        }
      );
      return;
    }

    // Standalone browser preview fallback
    if (typeof window !== "undefined" && typeof window.open === "function") {
      state.popupWin = window.open(dialogUrl, "_blank");
    }
  }

  function applyTheme() {
    document.documentElement.setAttribute("data-theme", state.theme);
    localStorage.setItem("ep_theme", state.theme);
    $("addinSun").classList.toggle("hidden", state.theme !== "dark");
    $("addinMoon").classList.toggle("hidden", state.theme === "dark");
    renderActiveSheet();
  }

  function applyLang() {
    document.documentElement.lang = state.lang;
    document.documentElement.dir = state.lang === "ar" ? "rtl" : "ltr";
    localStorage.setItem("ep_lang", state.lang);
    $("addinLangBtn").textContent = state.lang === "ar" ? "EN" : "ع";

    const dict = ADDIN_DICT[state.lang] || ADDIN_DICT.ar;
    document.querySelectorAll("[data-addin-i18n]").forEach((el) => {
      const k = el.dataset.addinI18n;
      if (dict[k]) el.textContent = dict[k];
    });
    document.querySelectorAll("[data-addin-placeholder]").forEach((el) => {
      const k = el.dataset.addinPlaceholder;
      if (dict[k]) el.placeholder = dict[k];
    });
    document.querySelectorAll("[data-addin-title]").forEach((el) => {
      const k = el.dataset.addinTitle;
      if (dict[k]) el.title = dict[k];
    });

    const pill = $("addinModePill");
    if (pill) {
      pill.textContent = state.isExcelHost
        ? msg("متصل بـ Excel مباشرة ✓", "Live Excel Connected ✓")
        : msg("وضع المعاينة", "Preview Mode");
    }

    renderSheetStrip();
    if (state.activeView === "overview") openOverview();
    else renderActiveSheet();
  }

  function bindEvents() {
    if ($("addinFullscreenBtn")) {
      $("addinFullscreenBtn").addEventListener("click", () => openFullscreenStudio());
    }
    if ($("addinOpenFullDashBtn")) {
      $("addinOpenFullDashBtn").addEventListener("click", () => openFullscreenStudio("dashboard"));
    }
    if ($("overviewCrossBtn")) {
      $("overviewCrossBtn").addEventListener("click", openCrossAnalyticsModal);
    }
    if ($("addinFormatColBtn")) {
      $("addinFormatColBtn").addEventListener("click", () => {
        const sh = getActiveSheet();
        if (sh) openFormatColModal(sh);
      });
    }
    if ($("addinSaveDashBtn")) {
      $("addinSaveDashBtn").addEventListener("click", async () => {
        const sh = getActiveSheet();
        if (!sh) return;
        const dash = state.lastDash || (window.BrowserAnalytics && window.BrowserAnalytics.computeSmartDashboard(sh, { lang: state.lang }));
        if (!dash) return;
        const headers = [msg("المؤشر / المجموعة", "Metric / Group"), msg("القيمة", "Value"), msg("تفاصيل", "Details")];
        const rows = [];
        (dash.kpis || []).forEach((k) => rows.push([k.label || k.title || "", k.value ?? "", k.subtitle || "KPI"]));
        (dash.charts || []).slice(0, 2).forEach((ch) => {
          rows.push(["—", "—", ch.title || ch.type]);
          (ch.items || []).slice(0, 12).forEach((it) => rows.push([it.label, it.value, it.share_pct != null ? `${it.share_pct}%` : ""]));
        });
        await writeReportSheetToExcel(`Dash_${sh.name}`, headers, rows, "bar");
      });
    }

    $("addinSyncBtn").addEventListener("click", () => syncFromExcel(true));
    $("addinThemeBtn").addEventListener("click", () => {
      state.theme = state.theme === "dark" ? "light" : "dark";
      applyTheme();
    });
    $("addinLangBtn").addEventListener("click", () => {
      state.lang = state.lang === "ar" ? "en" : "ar";
      applyLang();
    });

    document.querySelectorAll(".addin-tab-btn").forEach((b) =>
      b.addEventListener("click", () => switchTab(b.dataset.tab))
    );

    $("overviewNewSheetBtn").addEventListener("click", openCreateSheetModal);
    if ($("overviewTemplatesBtn")) {
      $("overviewTemplatesBtn").addEventListener("click", openAddinTemplatesModal);
    }

    $("addinSearchInput").addEventListener("input", (e) => {
      const sh = getActiveSheet();
      if (!sh) return;
      const ui = getUi(sh.name);
      ui.search = e.target.value;
      ui.page = 1;
      renderDataTab(sh);
    });

    $("addinPrevBtn").addEventListener("click", () => {
      const sh = getActiveSheet();
      if (!sh) return;
      const ui = getUi(sh.name);
      if (ui.page > 1) { ui.page -= 1; renderDataTab(sh); }
    });
    $("addinNextBtn").addEventListener("click", () => {
      const sh = getActiveSheet();
      if (!sh) return;
      const ui = getUi(sh.name);
      ui.page += 1;
      renderDataTab(sh);
    });

    $("addinAddRowBtn").addEventListener("click", () => { const sh = getActiveSheet(); if (sh) openRowModal(sh, null); });
    if ($("addinPasteBtn")) {
      $("addinPasteBtn").addEventListener("click", () => {
        const sh = getActiveSheet();
        if (sh) openAddinPasteModal(sh);
      });
    }
    if ($("addinLookupBtn")) {
      $("addinLookupBtn").addEventListener("click", () => {
        const sh = getActiveSheet();
        if (sh) openAddinLookupModal(sh);
      });
    }
    $("addinAddColBtn").addEventListener("click", () => { const sh = getActiveSheet(); if (sh) openAddColModal(sh); });
    $("addinFilterBtn").addEventListener("click", () => { const sh = getActiveSheet(); if (sh) openFilterModal(sh); });
    $("addinCleanBtn").addEventListener("click", () => { const sh = getActiveSheet(); if (sh) openCleanModal(sh); });

    $("addinDeleteSelBtn").addEventListener("click", () => {
      const sh = getActiveSheet();
      if (!sh) return;
      const ui = getUi(sh.name);
      const rows = sh.rows.filter((r) => ui.selectedIds.has(r._id));
      if (!rows.length) return;
      openConfirm(
        msg("حذف السجلات المحددة", "Delete Selected Rows"),
        msg(`هل أنت متأكد من حذف ${rows.length} سجل؟`, `Are you sure you want to delete ${rows.length} row(s)?`),
        async () => {
          ui.selectedIds.clear();
          await deleteRowsLive(sh, rows);
        }
      );
    });

    $("addinRenameSheetBtn").addEventListener("click", () => {
      const sh = getActiveSheet();
      if (!sh) return;
      openPrompt(
        msg("إعادة تسمية الشيت", "Rename Sheet"),
        msg("الاسم الجديد للشيت:", "New sheet name:"),
        sh.name,
        async (nn) => {
          if (nn !== sh.name) await renameSheetLive(sh.name, nn);
        }
      );
    });
    $("addinDupSheetBtn").addEventListener("click", () => { const sh = getActiveSheet(); if (sh) duplicateSheetLive(sh.name); });
    $("addinDelSheetBtn").addEventListener("click", () => {
      const sh = getActiveSheet();
      if (!sh) return;
      openConfirm(
        msg("حذف الشيت", "Delete Sheet"),
        msg(`هل أنت متأكد من حذف الشيت "${sh.name}"؟`, `Are you sure you want to delete sheet "${sh.name}"?`),
        async () => {
          await deleteSheetLive(sh.name);
        }
      );
    });

    // Native Excel Insert Buttons
    $("addinInsertSummaryBtn").addEventListener("click", () => {
      const sh = getActiveSheet();
      if (!sh) return;
      const matrix = sh.columns.map((col) => {
        const nonEmpty = sh.rows.map((r) => r.values[col]).filter((v) => v !== "" && v !== null && v !== undefined);
        const nums = sh.columnTypes[col] === "number" ? nonEmpty.map(toNum).filter((n) => n !== null) : [];
        const sum = nums.length ? nums.reduce((a, b) => a + b, 0) : "";
        const avg = nums.length ? Number((sum / nums.length).toFixed(2)) : "";
        return [col, sh.columnTypes[col], nonEmpty.length, new Set(nonEmpty.map(String)).size, sum, avg];
      });
      writeReportSheetToExcel(`Summary_${sh.name}`, ["Column", "Type", "Non-Empty", "Unique", "Sum", "Average"], matrix);
    });

    ["addinPivotGroup", "addinPivotAgg", "addinPivotVal"].forEach((id) =>
      $(id).addEventListener("change", () => { const sh = getActiveSheet(); if (sh) renderPivotTab(sh); })
    );
    $("addinInsertPivotBtn").addEventListener("click", () => {
      const sh = getActiveSheet();
      if (!sh || !state.lastPivot) return;
      const { groupCol, agg, valCol, items } = state.lastPivot;
      const matrix = items.map((it) => [it.label, it.value, it.row_count, it.share_pct ?? ""]);
      writeReportSheetToExcel(`Pivot_${sh.name}`, [groupCol, `${agg}(${valCol || "rows"})`, "Count", "Share %"], matrix, "bar");
    });

    ["addinChartType", "addinChartX", "addinChartAgg", "addinChartY"].forEach((id) =>
      $(id).addEventListener("change", () => { const sh = getActiveSheet(); if (sh) renderChartsTab(sh); })
    );
    if ($("addinChartSeries")) {
      $("addinChartSeries").addEventListener("change", () => { const sh = getActiveSheet(); if (sh) renderChartsTab(sh); });
    }
    $("addinInsertChartBtn").addEventListener("click", () => {
      const sh = getActiveSheet();
      if (!sh) return;
      const xCol = $("addinChartX").value;
      const agg = $("addinChartAgg").value;
      const yCol = $("addinChartY").value;
      const cType = $("addinChartType").value;
      const { items } = addinChart(sh);
      const matrix = items.map((it) => [it.label, it.value]);
      writeReportSheetToExcel(`Chart_${sh.name}`, cType === "histogram" ? [yCol, msg("العدد", "Count")] : [xCol, `${agg}(${yCol || "rows"})`], matrix, cType);
    });
    $("addinDownloadPngBtn").addEventListener("click", () => {
      if (state.activeChartInst) state.activeChartInst.downloadPng(`${state.activeSheetName || "chart"}.png`);
    });

    $("modalCloseBtn").addEventListener("click", closeModal);
    $("modalBackdrop").addEventListener("click", (e) => { if (e.target === $("modalBackdrop")) closeModal(); });

    if (typeof document.addEventListener === "function") {
      document.addEventListener("paste", (e) => {
        if (state.activeView !== "sheet" || state.activeTab !== "data") return;
        const backdrop = $("modalBackdrop");
        if (backdrop && !backdrop.classList.contains("hidden")) return;
        const active = document.activeElement;
        if (active) {
          const tag = (active.tagName || "").toUpperCase();
          if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT" || active.isContentEditable) return;
        }
        const sh = getActiveSheet();
        const clip = e.clipboardData ? e.clipboardData.getData("text/plain") : "";
        if (!sh || !clip || !clip.trim()) return;
        e.preventDefault();
        openAddinPasteModal(sh, clip);
      });
    }
  }

  // --- Bootstrap Office.js (or Preview Fallback) ---

  async function bootstrap(isExcel) {
    state.isExcelHost = isExcel;
    applyTheme();
    applyLang();
    if (!eventsBound) { bindEvents(); eventsBound = true; }

    const pill = $("addinModePill");
    if (isExcel) {
      pill.textContent = msg("متصل بـ Excel مباشرة ✓", "Live Excel Connected ✓");
      pill.classList.remove("preview");
      $("previewBanner").classList.add("hidden");

      // Auto-follow worksheet switches inside Excel!
      try {
        await Excel.run(async (context) => {
          context.workbook.worksheets.onActivated.add(async (event) => {
            if (activationTickets.delete(event.worksheetId)) return;
            if (state.activeView === "sheet" && getActiveSheet()?.excelId === event.worksheetId) return;
            await syncFromExcel(false);
          });
          await context.sync();
        });
      } catch {
        // Older Excel versions may not support onActivated
      }
    } else {
      pill.textContent = msg("وضع المعاينة", "Preview Mode");
      pill.classList.add("preview");
      $("previewBanner").classList.remove("hidden");
    }

    await syncFromExcel(false);
  }

  let booted = false, eventsBound = false;
  function safeBoot(isExcel) {
    if (booted && (!isExcel || state.isExcelHost)) return;
    booted = true;
    bootstrap(isExcel);
  }

  function resolveIsExcelHost(info) {
    if (info && typeof Office !== "undefined" && Office.HostType && info.host === Office.HostType.Excel) return true;
    if (info && String(info.host || "").toLowerCase() === "excel") return true;
    if (typeof Excel !== "undefined" && Excel && typeof Excel.run === "function") return true;
    return false;
  }

  function connectOffice() {
    if (typeof Office === "undefined" || !Office.onReady) return false;
    Office.onReady((info) => safeBoot(resolveIsExcelHost(info)));
    return true;
  }
  if (!connectOffice()) {
    document.querySelector('script[src*="appsforoffice.microsoft.com"]')?.addEventListener("load", connectOffice, { once: true });
    if (!isDefinitelyInsideExcelUrl()) {
      if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", () => safeBoot(false), { once: true });
      else safeBoot(false);
    }
  } else {
    setTimeout(() => {
      if (!isDefinitelyInsideExcelUrl()) {
        safeBoot(false);
      } else if (!state.isExcelHost && typeof Excel !== "undefined" && typeof Excel.run === "function") {
        safeBoot(true);
      }
    }, 1800);
  }
})();
