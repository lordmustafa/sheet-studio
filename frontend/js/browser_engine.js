/* SheetStudio Zero-Install Browser Engine (Static / GitHub Pages Mode)
 * Automatically activates when no Python FastAPI backend is running (e.g. on GitHub Pages),
 * allowing ANY non-technical user to open the link and use 100% of SheetStudio (all sheets,
 * CRUD, inline edit, formulas, filters, cleaning, analytics, pivot, charts & XLSX/CSV/JSON export)
 * directly in their browser with zero installation!
 */

window.BrowserWorkbookEngine = (function () {
  const DEMO_SHEETS = window.DEMO_WORKBOOK_SHEETS || [
    {
      name: "المبيعات",
      columns: ["رقم الفاتورة", "التاريخ", "العميل", "المدينة", "الفئة", "الكمية", "سعر الوحدة", "الإجمالي", "الحالة"],
      rows: [
        ["INV-1001", "2026-01-05", "شركة النور للتجارة", "بغداد", "أجهزة حاسوب", 4, 850, 3400, "مدفوعة"],
        ["INV-1002", "2026-01-09", "مؤسسة الأفق", "البصرة", "شاشات", 10, 220, 2200, "مدفوعة"],
        ["INV-1003", "2026-01-14", "مكتب الريادة", "أربيل", "طابعات", 3, 310, 930, "قيد الانتظار"],
        ["INV-1004", "2026-01-18", "شركة دجلة التقنية", "بغداد", "أجهزة حاسوب", 6, 900, 5400, "مدفوعة"],
        ["INV-1005", "2026-01-24", "متجر المستقبل", "النجف", "ملحقات", 25, 35, 875, "مدفوعة"],
        ["INV-1006", "2026-02-02", "شركة الفرات", "بغداد", "شبكات", 8, 160, 1280, "مدفوعة"],
        ["INV-1007", "2026-02-07", "مجموعة السلام", "أربيل", "شاشات", 12, 240, 2880, "مدفوعة"],
        ["INV-1008", "2026-02-12", "مركز الإبداع", "البصرة", "أجهزة حاسوب", 5, 880, 4400, "قيد الانتظار"],
        ["INV-1009", "2026-02-19", "شركة الروافد", "الموصل", "طابعات", 4, 295, 1180, "مدفوعة"],
        ["INV-1010", "2026-02-26", "دار التقنية الحديثة", "بغداد", "شبكات", 15, 145, 2175, "مدفوعة"],
        ["INV-1011", "2026-03-04", "مؤسسة البناء الذكي", "أربيل", "أجهزة حاسوب", 7, 920, 6440, "مدفوعة"],
        ["INV-1012", "2026-03-11", "شركة الشرق الأوسط", "البصرة", "ملحقات", 40, 28, 1120, "ملغاة"],
      ],
    },
    {
      name: "الموظفين",
      columns: ["الرقم الوظيفي", "الاسم الكامل", "القسم", "المسمى الوظيفي", "الراتب الشهري", "سنوات الخبرة", "البريد الإلكتروني", "الحالة"],
      rows: [
        ["EMP-01", "أحمد كريم الجبوري", "التطوير", "مهندس برمجيات أول", 2400, 6, "ahmed@company.iq", "نشط"],
        ["EMP-02", "سارة علي المنصور", "التصميم", "مصممة واجهات UI/UX", 1850, 4, "sara@company.iq", "نشط"],
        ["EMP-03", "مصطفى حسن العزاوي", "المبيعات", "مدير مبيعات إقليمي", 2100, 5, "mustafa@company.iq", "نشط"],
        ["EMP-04", "نور الهدى طارق", "المالية", "محاسبة رئيسية", 1950, 7, "noor@company.iq", "نشط"],
        ["EMP-05", "علي حسين الساعدي", "التطوير", "مطور بايثون", 2200, 5, "ali@company.iq", "نشط"],
        ["EMP-06", "زينب محمد الدليمي", "الموارد البشرية", "أخصائية موارد بشرية", 1500, 3, "zainab@company.iq", "نشط"],
        ["EMP-07", "عمر خالد الربيعي", "الدعم الفني", "مهندس شبكات", 1650, 4, "omar@company.iq", "في إجازة"],
        ["EMP-08", "مريم فاضل الشمري", "المبيعات", "مسؤولة حسابات عملاء", 1450, 2, "mariam@company.iq", "نشط"],
      ],
    },
    {
      name: "المخزون",
      columns: ["رمز المنتج", "اسم المنتج", "الفئة", "المخزن", "الكمية المتوفرة", "الحد الأدنى", "سعر التكلفة", "سعر البيع"],
      rows: [
        ["SKU-101", "لابتوب ThinkPad X1", "أجهزة حاسوب", "مخزن بغداد الرئيسي", 18, 5, 720, 900],
        ["SKU-102", "لابتوب Dell XPS 15", "أجهزة حاسوب", "مخزن بغداد الرئيسي", 11, 5, 780, 950],
        ["SKU-103", "شاشة LG 27 بوصة 4K", "شاشات", "مخزن أربيل", 32, 10, 175, 240],
        ["SKU-104", "شاشة Samsung 24 بوصة", "شاشات", "مخزن البصرة", 24, 8, 150, 210],
        ["SKU-105", "طابعة HP LaserJet Pro", "طابعات", "مخزن بغداد الرئيسي", 9, 4, 230, 310],
        ["SKU-106", "راوتر MikroTik Enterprise", "شبكات", "مخزن أربيل", 27, 10, 110, 165],
      ],
    },
    {
      name: "المصروفات",
      columns: ["التاريخ", "البند", "القسم", "طريقة الدفع", "المبلغ", "ملاحظات"],
      rows: [
        ["2026-01-03", "إيجار المكتب الرئيسي", "الإدارة", "تحويل بنكي", 3200, "إيجار شهر يناير"],
        ["2026-01-10", "اشتراكات سحابية Microsoft 365", "التطوير", "بطاقة ائتمان", 640, "رخص شهرية"],
        ["2026-01-15", "حملة إعلانات رقمية", "التسويق", "بطاقة ائتمان", 1150, "حملة الربع الأول"],
        ["2026-02-03", "إيجار المكتب الرئيسي", "الإدارة", "تحويل بنكي", 3200, "إيجار شهر فبراير"],
        ["2026-02-20", "تدريب وورش عمل للموظفين", "الموارد البشرية", "تحويل بنكي", 900, "ورشة تحليل البيانات"],
      ],
    },
  ];

  let sheetJsPromise;
  async function ensureSheetJS() {
    if (window.XLSX) return window.XLSX;
    if (!sheetJsPromise) {
      sheetJsPromise = new Promise((resolve, reject) => {
        const script = document.createElement("script");
        script.src = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
        script.onload = () => window.XLSX ? resolve(window.XLSX) : reject(new Error("Excel parser unavailable"));
        script.onerror = () => reject(new Error("Could not load the Excel parser. Check your connection."));
        document.head.appendChild(script);
      }).catch(err => { sheetJsPromise = null; throw err; });
    }
    return sheetJsPromise;
  }

  const formats = window.SheetFormat;
  const analytics = window.BrowserAnalytics;
  const toNum = formats.parseNumber;
  const minimum = values => values.reduce((lo, n) => Math.min(lo, n), Infinity);
  const maximum = values => values.reduce((hi, n) => Math.max(hi, n), -Infinity);
  const numericType = type => ["integer", "number", "currency", "percentage"].includes(type);
  const blank = value => value == null || String(value).trim() === "";

  function coerce(v) {
    if (v === null || v === undefined) return "";
    if (typeof v === "number" || typeof v === "boolean") return v;
    const s = String(v).trim();
    if (!s) return "";
    if (s.toLowerCase() === "true") return true;
    if (s.toLowerCase() === "false") return false;
    if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(s)) return Number(s);
    return s;
  }

  const store = {
    filename: null,
    source_url: null,
    provider: null,
    loaded_at: null,
    dirty: false,
    sheets: new Map(), // name -> { name, columns, rows: [{_id, values}], nextId, undo:[], redo:[] }
  };

  const sheetSummary = analytics.sheetSummary;
  const overview = () => analytics.overview(store);
  function snapshot(sheet) {
    return JSON.stringify({ columns: sheet.columns, rows: sheet.rows, column_formats: sheet.column_formats || {}, nextId: sheet.nextId, dashboard_payload: sheet.dashboard_payload });
  }

  function pushUndo(sheet) {
    sheet.undo.push(snapshot(sheet));
    if (sheet.undo.length > 25) sheet.undo.shift();
    sheet.redo = [];
    store.dirty = true;
  }

  function updateCells(sheet, columns, transform) {
    if (columns.some(c => !sheet.columns.includes(c))) throw new Error("Column not found");
    let changed = 0;
    for (const row of sheet.rows) for (const col of columns) {
      const old = row.values[col], value = transform(old);
      if (old === value) continue;
      if (!changed) pushUndo(sheet);
      row.values[col] = value;
      changed++;
    }
    return changed;
  }

  function buildSheetFromGrid(name, grid, formatAt) {
    const raw = (grid || []).filter((r) => Array.isArray(r));
    while (raw.length && raw[raw.length - 1].every((c) => c == null || String(c).trim() === "")) raw.pop();
    if (!raw.length) return { name, columns: ["Column 1"], rows: [], nextId: 1, undo: [], redo: [] };

    let hIdx = 0, best = -1e9;
    for (let i = 0; i < Math.min(raw.length, 10); i++) {
      const ne = raw[i].filter((c) => c != null && String(c).trim() !== "");
      if (!ne.length) continue;
      let sc = ne.length * 2 - i * 0.25;
      if (ne.length === 1 && i + 1 < raw.length && raw[i + 1].filter((c) => c != null && String(c).trim() !== "").length > 1) sc -= 5;
      if (sc > best) { best = sc; hIdx = i; }
    }
    const hdr = raw[hIdx];
    const width = raw.slice(hIdx).reduce((w, row) => Math.max(w, row.length), 1);
    const seen = new Set();
    const columns = [];
    for (let i = 0; i < width; i++) {
      let b = hdr[i] != null && String(hdr[i]).trim() !== "" ? String(hdr[i]).trim() : `Column ${i + 1}`;
      const base = b;
      for (let n = 2; seen.has(b); n++) b = base + " (" + n + ")";
      seen.add(b);
      columns.push(b);
    }
    let nextId = 1;
    const rows = [], column_formats = Object.create(null);
    for (let r = hIdx + 1; r < raw.length; r++) {
      if (raw[r].every((c) => c == null || String(c).trim() === "")) continue;
      const values = Object.create(null);
      columns.forEach((col, cIdx) => {
        const v = raw[r][cIdx];
        if (formatAt && !column_formats[col] && !blank(v)) {
          const spec = formatAt(r, cIdx, v);
          if (spec) column_formats[col] = spec;
        }
        values[col] = v instanceof Date ? v.toISOString().replace(/T00:00:00.000Z$/, "").replace("T", " ").replace(/\.000Z$/, "") : v ?? "";
      });
      rows.push({ _id: nextId++, values });
    }
    return { name, columns, rows, nextId, column_formats, undo: [], redo: [] };
  }

  async function parseArrayBuffer(buf, filename, sourceUrl = null, provider = "browser") {
    const XLSX = await ensureSheetJS();
    const wb = XLSX.read(buf, { type: "array", cellDates: true, cellNF: true, UTC: true });
    const imported = new Map();
    if (!wb.SheetNames.length) throw new Error("Workbook has no worksheets");
    wb.SheetNames.forEach((sName) => {
      const ws = wb.Sheets[sName];
      const grid = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
      const name = analytics.uniqueName(sName, imported.keys());
      const start = ws["!ref"] && XLSX.utils.decode_range(ws["!ref"]).s;
      const formatAt = start && ((r, c, v) => {
        const address = XLSX.utils.encode_cell({ r: r + start.r, c: c + start.c });
        return formats.fromExcelFormat(ws[address]?.z, v);
      });
      imported.set(name, buildSheetFromGrid(name, grid, formatAt));
    });
    store.sheets = imported;
    store.filename = filename;
    store.source_url = sourceUrl;
    store.provider = provider;
    store.loaded_at = new Date().toISOString().slice(0, 19).replace("T", " ");
    store.dirty = false;
    return overview();
  }

  function normKey(v) {
    if (v === null || v === undefined || v === "") return "";
    const n = toNum(v);
    if (n !== null && Number.isInteger(n)) return String(n);
    return String(v).trim().toLowerCase();
  }

  const uniqueSheetName = base => analytics.uniqueName(base, store.sheets.keys());
  const matchSingleFilter = analytics.matches;

  function requestedName(raw, oldName) {
    const name = analytics.safeName(raw);
    if (!name || [...store.sheets.keys()].some(k => k !== oldName && k.toLowerCase() === name.toLowerCase())) {
      throw new Error("Invalid or duplicate sheet name");
    }
    return name;
  }

  function filterAndSortRows(sh, { search = "", filters = [], filter_logic = "and", sort_by = null, sort_dir = "asc" } = {}) {
    let rows = [...sh.rows];
    const q = (search || "").trim().toLowerCase();
    if (q) rows = rows.filter((r) => sh.columns.some((c) => String(r.values[c] ?? "").toLowerCase().includes(q)));
    const validF = (filters || []).filter((f) => sh.columns.includes(f.column));
    if (validF.length) {
      const useOr = (filter_logic || "and").toLowerCase() === "or";
      rows = rows.filter((r) => {
        const res = validF.map((f) => matchSingleFilter(r.values[f.column], f));
        return useOr ? res.some(Boolean) : res.every(Boolean);
      });
    }
    if (sort_by && sh.columns.includes(sort_by)) {
      const mul = sort_dir === "desc" ? -1 : 1;
      rows.sort((a, b) => {
        const av = a.values[sort_by], bv = b.values[sort_by];
        if (blank(av) || blank(bv)) return Number(blank(av)) - Number(blank(bv));
        const an = toNum(av), bn = toNum(bv);
        if ((an === null) !== (bn === null)) return (an === null ? 1 : -1) * mul;
        if (an !== null && bn !== null) return (an - bn) * mul;
        return String(a.values[sort_by] ?? "").localeCompare(String(b.values[sort_by] ?? "")) * mul;
      });
    }
    return rows;
  }

  function loadDemo() {
    store.sheets.clear();
    const dataset = window.DEMO_WORKBOOK_SHEETS || DEMO_SHEETS;
    for (const d of dataset) {
      store.sheets.set(d.name, buildSheetFromGrid(d.name, [d.columns, ...d.rows]));
    }
    store.filename = "منظومة_الأعمال_المتكاملة_7_شيتات.xlsx";
    store.source_url = null;
    store.provider = "demo";
    store.loaded_at = new Date().toISOString().slice(0, 19).replace("T", " ");
    store.dirty = false;
    return overview();
  }

  function getTemplatesList(lang = "ar") {
    const loc = String(lang || "ar").toLowerCase().startsWith("en") ? "en" : "ar";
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

  function loadTemplate(templateId, lang = "ar") {
    const loc = String(lang || "ar").toLowerCase().startsWith("en") ? "en" : "ar";
    const catalog = window.EXCEL_TEMPLATES_CATALOG || [];
    const tpl = catalog.find((t) => t.id === templateId);
    if (!tpl) throw new Error(`Template '${templateId}' not found`);
    const info = tpl[loc] || tpl.ar;
    store.sheets.clear();
    for (const sh of info.sheets) {
      const safeName = String(sh.name || "Sheet").replace(/[\[\]:*?/\\]/g, "_").slice(0, 31);
      store.sheets.set(safeName, {
        name: safeName,
        columns: [...sh.columns],
        rows: [],
        nextId: 1,
        undo: [],
        redo: [],
      });
    }
    store.filename = info.filename;
    store.source_url = null;
    store.provider = "template";
    store.loaded_at = new Date().toISOString().slice(0, 19).replace("T", " ");
    store.dirty = false;
    return overview();
  }

  async function triggerTemplateExport(templateId, lang = "ar") {
    const loc = String(lang || "ar").toLowerCase().startsWith("en") ? "en" : "ar";
    const catalog = window.EXCEL_TEMPLATES_CATALOG || [];
    const tpl = catalog.find((t) => t.id === templateId);
    if (!tpl) throw new Error(`Template '${templateId}' not found`);
    const info = tpl[loc] || tpl.ar;
    const XLSX = await ensureSheetJS();
    const wb = XLSX.utils.book_new();
    wb.Workbook = { Views: [{ RTL: loc === "ar" }] };
    for (const sh of info.sheets) {
      const ws = XLSX.utils.aoa_to_sheet([sh.columns]);
      ws["!cols"] = sh.columns.map((c) => ({ wch: Math.max(String(c).length + 8, 16) }));
      const safeName = String(sh.name || "Sheet").replace(/[\[\]:*?/\\]/g, "_").slice(0, 31);
      XLSX.utils.book_append_sheet(wb, ws, safeName);
    }
    XLSX.writeFile(wb, info.filename);
  }

  // Tokenize once per calculated column. The parser only produces arithmetic operations.
  function compileFormula(formula, columns) {
    const source = String(formula).trim().replace(/^=/, "").trim();
    const tokens = source.match(/\[[^\]]+\]|(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|[a-z]+|\*\*|\/\/|[^\s]/gi) || [];
    if (tokens.length > 1024) throw new Error("Formula too long");
    let pos = 0;
    const take = token => tokens[pos] === token && (++pos > 0);
    const expect = token => { if (!take(token)) throw new Error("Expected " + token); };
    function atom() {
      if (take("(")) { const result = expression(); expect(")"); return result; }
      const token = tokens[pos++];
      if (!token) throw new Error("Expected a value");
      if (/^[\d.]/.test(token) && Number.isFinite(Number(token))) return () => Number(token);
      if (token.startsWith("[")) {
        const column = token.slice(1, -1).trim();
        if (!columns.includes(column)) throw new Error("Unknown column: " + column);
        return values => toNum(values[column]) ?? 0;
      }
      const name = token.toLowerCase();
      if (!["abs", "round", "min", "max"].includes(name)) throw new Error("Unsupported formula token: " + token);
      expect("(");
      const args = [expression()];
      while (take(",")) args.push(expression());
      expect(")");
      if ((name === "abs" && args.length !== 1) || (name === "round" && args.length > 2)) throw new Error("Wrong argument count");
      return values => {
        const ns = args.map(arg => arg(values));
        if (name === "abs") return Math.abs(ns[0]);
        if (name === "min") return minimum(ns);
        if (name === "max") return maximum(ns);
        const scale = 10 ** Math.max(-308, Math.min(308, Math.trunc(ns[1] || 0)));
        const n = ns[0] * scale, lo = Math.floor(n);
        return (n - lo === .5 ? lo + Math.abs(lo % 2) : Math.round(n)) / scale;
      };
    }
    function unary() {
      if (take("-")) { const v = unary(); return r => -v(r); }
      if (take("+")) return unary();
      const left = atom();
      if (!take("**")) return left;
      const right = unary();
      return r => { const exp = right(r); return Math.abs(exp) <= 12 ? left(r) ** exp : 0; };
    }
    function product() {
      let result = unary();
      while (["*", "/", "//", "%"].includes(tokens[pos])) {
        const op = tokens[pos++], left = result, right = unary();
        result = r => {
          const a = left(r), b = right(r);
          if (op === "*") return a * b;
          if (!b) return 0;
          if (op === "/") return a / b;
          return op === "//" ? Math.floor(a / b) : a - b * Math.floor(a / b);
        };
      }
      return result;
    }
    function expression() {
      let result = product();
      while (tokens[pos] === "+" || tokens[pos] === "-") {
        const op = tokens[pos++], left = result, right = product();
        result = r => op === "+" ? left(r) + right(r) : left(r) - right(r);
      }
      return result;
    }
    const compiled = expression();
    if (pos !== tokens.length) throw new Error("Unexpected formula token");
    return row => { const n = compiled(row); return Number.isFinite(n) ? Number(n.toFixed(4)) : ""; };
  }

  function writeWorksheet(XLSX, wb, sheet) {
    const grid = [sheet.columns];
    for (const { values } of sheet.rows) grid.push(sheet.columns.map(c => {
      const value = values[c] ?? "", spec = sheet.column_formats?.[c];
      if (!spec || value === "") return value;
      const result = formats.coerceValue(value, spec);
      if (!result.ok) return value;
      if (spec.type === "date" || spec.type === "datetime") {
        const iso = result.value.replace(" ", "T");
        const ms = Date.parse(iso.includes("T") ? iso + "Z" : iso + "T00:00:00Z");
        const serial = ms / 86400000 + 25569;
        return serial < 61 ? serial - 1 : serial;
      }
      return result.value;
    }));
    const ws = XLSX.utils.aoa_to_sheet(grid);
    ws["!cols"] = sheet.columns.map((col, c) => {
      const spec = sheet.column_formats?.[col], code = spec && formats.getExcelNumFmt(spec);
      let width = col.length;
      for (let r = 1; r < grid.length; r++) {
        if (code) {
          const cell = ws[XLSX.utils.encode_cell({ c, r })];
          if (cell) cell.z = code;
        }
        width = Math.max(width, String(sheet.rows[r - 1].values[col] ?? "").length);
      }
      return { wch: Math.min(60, Math.max(12, width + 3)) };
    });
    XLSX.utils.book_append_sheet(wb, ws, analytics.uniqueName(sheet.name, wb.SheetNames));
  }

  // SheetJS writes the worksheet cells. Add standard OOXML chart and drawing parts
  // to its finished XLSX package, keeping chart series linked to editable source cells.
  const officeNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const drawingNS = "http://schemas.openxmlformats.org/drawingml/2006/";
  const packageNS = "http://schemas.openxmlformats.org/package/2006/relationships";
  const xml = value => String(value ?? "").replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, "")
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const rels = entries => '<Relationships xmlns="' + packageNS + '">' + entries.map(([id, kind, target]) =>
    '<Relationship Id="' + id + '" Type="' + officeNS + '/' + kind + '" Target="' + target + '"/>').join("") + '</Relationships>';

  function dashboardLayout(XLSX, wb, name, payload) {
    const ws = wb.Sheets[name], data = payload.snapshot, lang = payload.lang;
    const crossTitles = { rows_by_sheet: ["السجلات حسب الورقة", "Rows by sheet"], completeness_by_sheet: ["الاكتمال", "Completeness"],
      primary_totals_by_sheet: ["إجمالي المقياس الرئيسي", "Primary totals"], health_radar: ["تقييم الصحة", "Health breakdown"] };
    const charts = Array.isArray(data.charts) ? data.charts : Object.entries(data.charts).map(([key, items]) => ({
      type: key === "health_radar" ? "radar" : "bar", items,
      title: crossTitles[key]?.[lang === "ar" ? 0 : 1] || key,
    }));
    const headerRows = [0], tables = [], originCol = 6;
    let row = 2;
    XLSX.utils.sheet_add_aoa(ws, [[payload.title]], { origin: { r: 0, c: originCol } });
    for (const chart of charts) {
      const title = chart["title_" + lang] || chart.title || chart.type;
      let table;
      if (chart.type === "scatter") table = [[chart.x_label, chart.y_label], ...chart.points.map(p => [p.x, p.y])];
      else if (chart.series?.length) table = [[chart.x_col, ...chart.series.map(s => s.name)],
        ...chart.labels.map((label, i) => [label, ...chart.series.map(s => s.values[i] ?? 0)])];
      else table = [[chart.x_col || (lang === "ar" ? "الفئة" : "Category"), chart.y_col || (lang === "ar" ? "القيمة" : "Value")],
        ...chart.items.map(item => [item.label, item.value])];
      if (table.length < 2) continue;
      XLSX.utils.sheet_add_aoa(ws, [[title], ...table], { origin: { r: row, c: originCol } });
      const header = row + 1, end = header + table.length - 1;
      headerRows.push(row, header);
      tables.push({ type: chart.type, title, header, end, col: originCol, columns: table[0], anchorRow: row });
      for (let c = originCol; c < originCol + table[0].length; c++) ws["!cols"][c] = { wch: 22 };
      row += Math.max(table.length + 3, 18);
    }
    return { name, headerRows, tables };
  }

  function chartXml(XLSX, name, table) {
    const { type, title, header, end, col, columns } = table;
    const sheet = "'" + name.replace(/'/g, "''") + "'!";
    const ref = (c, first, last) => {
      const letter = XLSX.utils.encode_col(c);
      return xml(sheet + "$" + letter + "$" + (first + 1) + (last !== undefined ? ":$" + letter + "$" + (last + 1) : ""));
    };
    const scatter = type === "scatter", circular = type === "pie" || type === "donut", horizontal = type === "hbar" || type === "funnel";
    const kinds = { scatter: "scatter", radar: "radar", pie: "pie", donut: "doughnut", line: "line", area: "area" };
    const kind = kinds[type] || "bar";
    const element = (key, val) => '<c:' + key + ' val="' + val + '"/>';
    let body = "";
    if (kind === "bar") body += element("barDir", horizontal ? "bar" : "col") + element("grouping", type === "stacked_bar" ? "stacked" : "clustered");
    else if (scatter) body += element("scatterStyle", "marker");
    else if (kind === "radar") body += element("radarStyle", "marker");
    else if (!circular) body += element("grouping", "standard");
    if (circular) body += element("varyColors", 1);
    const source = (role, refType, formula) => '<c:' + role + '><c:' + refType + 'Ref><c:f>' + formula + '</c:f></c:' + refType + 'Ref></c:' + role + '>';
    for (let i = 1; i < columns.length; i++) {
      body += '<c:ser>' + element("idx", i - 1) + element("order", i - 1) + source("tx", "str", ref(col + i, header)) +
        source(scatter ? "xVal" : "cat", scatter ? "num" : "str", ref(col, header + 1, end)) +
        source(scatter ? "yVal" : "val", "num", ref(col + i, header + 1, end)) + '</c:ser>';
    }
    if (kind === "doughnut") body += element("holeSize", 58);
    if (kind === "bar" && type === "stacked_bar") body += element("overlap", 100);
    if (!circular) body += element("axId", 1) + element("axId", 2);
    const axis = (axisType, id, pos, cross) => '<c:' + axisType + '>' + element("axId", id) +
      '<c:scaling>' + element("orientation", "minMax") + '</c:scaling>' + element("axPos", pos) +
      element("crossAx", cross) + element("crosses", "autoZero") + '</c:' + axisType + '>';
    const axes = circular ? "" : axis(scatter ? "valAx" : "catAx", 1, horizontal ? "l" : "b", 2) + axis("valAx", 2, horizontal ? "b" : "l", 1);
    return '<c:chartSpace xmlns:c="' + drawingNS + 'chart" xmlns:a="' + drawingNS + 'main"><c:chart><c:title><c:tx><c:rich>' +
      '<a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>' + xml(title) + '</a:t></a:r></a:p></c:rich></c:tx></c:title>' +
      '<c:plotArea><c:layout/><c:' + kind + 'Chart>' + body + '</c:' + kind + 'Chart>' + axes + '</c:plotArea>' +
      (columns.length > 2 || circular ? '<c:legend><c:legendPos val="r"/><c:layout/></c:legend>' : "") +
      element("plotVisOnly", 1) + '</c:chart></c:chartSpace>';
  }

  function chartAnchor(id, col, row, title) {
    return '<xdr:oneCellAnchor><xdr:from><xdr:col>' + col + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + row +
      '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="4572000" cy="2667000"/><xdr:graphicFrame macro="">' +
      '<xdr:nvGraphicFramePr><xdr:cNvPr id="' + id + '" name="' + xml(title) + '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="' + drawingNS +
      'chart"><c:chart xmlns:c="' + drawingNS + 'chart" xmlns:r="' + officeNS + '" r:id="rId' + id +
      '"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>';
  }

  function writeDashboardPackage(XLSX, wb, dashboards) {
    const cfb = XLSX.CFB;
    const archive = cfb.read(new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" })), { type: "buffer" });
    const encoder = new TextEncoder(), decoder = new TextDecoder();
    const get = path => decoder.decode(new Uint8Array(cfb.find(archive, "/" + path).content));
    const put = (path, value) => cfb.utils.cfb_add(archive, path, encoder.encode(value));
    let types = get("[Content_Types].xml"), styles = get("xl/styles.xml");
    const override = (path, suffix) => {
      types = types.replace("</Types>", '<Override PartName="/' + path + '" ContentType="application/vnd.openxmlformats-officedocument.' + suffix + '+xml"/></Types>');
    };
    function appendStyle(tag, entry) {
      let index;
      styles = styles.replace(new RegExp("<" + tag + String.raw`\b([^>]*?)count="(\d+)"([^>]*)>([\s\S]*?)</` + tag + ">"), (_, before, count, after, body) => {
        index = Number(count);
        return "<" + tag + before + 'count="' + (index + 1) + '"' + after + ">" + body + entry + "</" + tag + ">";
      });
      return index;
    }
    const font = appendStyle("fonts", '<font><b/><sz val="12"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>');
    const fill = appendStyle("fills", '<fill><patternFill patternType="solid"><fgColor rgb="FF176857"/><bgColor indexed="64"/></patternFill></fill>');
    const styleId = appendStyle("cellXfs", '<xf numFmtId="0" fontId="' + font + '" fillId="' + fill + '" borderId="0" xfId="0" applyFont="1" applyFill="1"/>');
    put("xl/styles.xml", styles);
    let chartId = 0;
    dashboards.forEach(({ name, headerRows, tables }, index) => {
      const sheetId = wb.SheetNames.indexOf(name) + 1, drawId = index + 1, wsPath = "xl/worksheets/sheet" + sheetId + ".xml";
      const drawPath = "xl/drawings/drawing" + drawId + ".xml", markers = [], bindings = [];
      const headers = new Set(headerRows.map(r => r + 1));
      let ws = get(wsPath).replace(/<c\b([^>]*?)\br="([A-Z]+)(\d+)"([^>]*?)>/g, (tag, pre, letter, r, post) => {
        if (!headers.has(Number(r)) || (Number(r) !== 1 && XLSX.utils.decode_col(letter) < 6)) return tag;
        const attrs = (pre + 'r="' + letter + r + '"' + post).replace(/\s+s="\d+"/g, "").replace(/\/\s*$/, "");
        return '<c' + attrs + ' s="' + styleId + '"' + (tag.endsWith("/>") ? "/>" : ">");
      });
      tables.forEach((table, idx) => {
        const chartPath = "xl/charts/chart" + (++chartId) + ".xml", id = idx + 1;
        put(chartPath, chartXml(XLSX, name, table));
        override(chartPath, "drawingml.chart");
        bindings.push(["rId" + id, "chart", "../charts/chart" + chartId + ".xml"]);
        markers.push(chartAnchor(id, table.col + table.columns.length + 1, table.anchorRow, table.title));
      });
      if (tables.length) {
        put(drawPath, '<xdr:wsDr xmlns:xdr="' + drawingNS + 'spreadsheetDrawing" xmlns:a="' + drawingNS + 'main">' + markers.join("") + '</xdr:wsDr>');
        override(drawPath, "drawing");
        put("xl/drawings/_rels/drawing" + drawId + ".xml.rels", rels(bindings));
        put("xl/worksheets/_rels/sheet" + sheetId + ".xml.rels", rels([["rIdDashboard", "drawing", "../drawings/drawing" + drawId + ".xml"]]));
        ws = ws.replace("</worksheet>", '<drawing xmlns:r="' + officeNS + '" r:id="rIdDashboard"/></worksheet>');
      }
      put(wsPath, ws);
    });
    put("[Content_Types].xml", types);
    const bytes = cfb.write(archive, { type: "buffer", fileType: "zip", compression: true });
    return new Blob([new Uint8Array(bytes)], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }

  function download(blob, filename) {
    const link = document.createElement("a"), url = URL.createObjectURL(blob);
    link.href = url; link.download = filename; link.click();
    setTimeout(() => URL.revokeObjectURL(url), 0);
  }

  function csvField(value) {
    let s = String(value ?? "");
    if (typeof value === "string" && (/^\s*[=+@-]/.test(s) || /^[\t\r\n]/.test(s))) s = "'" + s;
    return '"' + s.replace(/"/g, '""') + '"';
  }
  async function triggerExport(fmt, sheetName = null) {
    const sheet = sheetName && store.sheets.get(sheetName);
    if (sheetName && !sheet) throw new Error("Sheet not found");
    if (fmt === "xlsx") {
      const XLSX = await ensureSheetJS(), wb = XLSX.utils.book_new();
      wb.Workbook = { Views: [{ RTL: document.documentElement.dir === "rtl" || document.documentElement.lang === "ar" }] };
      const dashboards = [];
      for (const sh of sheet ? [sheet] : store.sheets.values()) {
        writeWorksheet(XLSX, wb, sh);
        if (sh.is_dashboard && sh.dashboard_payload) dashboards.push(dashboardLayout(XLSX, wb, wb.SheetNames.at(-1), sh.dashboard_payload));
      }
      const filename = sheet ? sheet.name + ".xlsx" : (store.filename || "workbook").replace(/\.[^.]+$/, "") + "_updated.xlsx";
      if (dashboards.length) download(writeDashboardPackage(XLSX, wb, dashboards), filename);
      else XLSX.writeFile(wb, filename);
      return;
    }
    if (!sheet) throw new Error("Choose a sheet to export");
    let blob;
    if (fmt === "csv") {
      const lines = [sheet.columns.map(csvField).join(",")];
      for (const row of sheet.rows) lines.push(sheet.columns.map(c => csvField(row.values[c])).join(","));
      blob = new Blob(["\uFEFF" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
    } else if (fmt === "json") blob = new Blob([JSON.stringify(sheet.rows.map(r => r.values), null, 2)], { type: "application/json" });
    else throw new Error("Unsupported export format");
    download(blob, sheet.name + "." + fmt);
  }

  function formatColumns(sh, body) {
    const requests = body.columns || [body];
    if (!requests.length) throw new Error("Select at least one column");
    const plans = requests.map(req => {
      if (!sh.columns.includes(req.column)) throw new Error("Column not found");
      const spec = formats.normalize(req.format);
      let converted = 0, failed = 0;
      const values = sh.rows.map(row => {
        const raw = row.values[req.column];
        const r = formats.coerceValue(raw, spec);
        if (!r.ok && req.convert_values !== false) failed++;
        if (req.convert_values === false || blank(raw)) return raw;
        if (r.ok) { converted++; return r.value; }
        if (["blank", "empty", "clear"].includes(req.on_error)) return "";
        if (req.on_error === "default") return formats.coerceValue(req.default_value ?? "", spec).value;
        return raw;
      });
      if (spec.type === "percentage" && req.convert_values !== false) spec.percent_scale = "fraction";
      return { column: req.column, format: spec, values, converted, failed };
    });
    const changed = plans.some(plan => JSON.stringify(sh.column_formats?.[plan.column]) !== JSON.stringify(plan.format) ||
      plan.values.some((v, i) => v !== sh.rows[i].values[plan.column]));
    if (changed) pushUndo(sh);
    sh.column_formats = Object.assign(Object.create(null), sh.column_formats);
    let converted_count = 0, failed_count = 0;
    for (const plan of plans) {
      sh.column_formats[plan.column] = plan.format;
      sh.rows.forEach((r, i) => { r.values[plan.column] = plan.values[i]; });
      converted_count += plan.converted; failed_count += plan.failed;
    }
    return { column: plans[0].column, format: plans[0].format, converted_count, failed_count, sheet: sheetSummary(sh), workbook: overview() };
  }

  const mutationListeners = new Set();
  function onMutation(cb) {
    if (typeof cb === "function") mutationListeners.add(cb);
    return () => mutationListeners.delete(cb);
  }
  function notifyMutation(path) {
    for (const cb of mutationListeners) {
      try {
        cb(path);
      } catch {
        // ignore listener errors
      }
    }
  }

  function importWorkbookSnapshot(snap = {}) {
    const sheetsArr = Array.isArray(snap.sheets) ? snap.sheets : [];
    const imported = new Map();
    for (const s of sheetsArr) {
      const safe = analytics.uniqueName(String(s.name || "Sheet"), imported.keys());
      const cols = Array.isArray(s.columns) && s.columns.length ? s.columns.map((c) => String(c)) : ["Column 1"];
      const rawRows = Array.isArray(s.rows) ? s.rows : [];
      let nextId = 1;
      const rows = rawRows.map((r) => {
        const vals = Object.create(null);
        const src = r && typeof r === "object" && !Array.isArray(r) && r.values ? r.values : r;
        if (Array.isArray(src)) {
          cols.forEach((col, i) => {
            vals[col] = src[i] ?? "";
          });
        } else if (src && typeof src === "object") {
          cols.forEach((col) => {
            vals[col] = src[col] ?? "";
          });
        } else {
          cols.forEach((col) => {
            vals[col] = "";
          });
        }
        return { _id: nextId++, values: vals };
      });
      const column_formats = Object.assign(Object.create(null), s.column_formats || {});
      imported.set(safe, {
        name: safe,
        columns: cols,
        rows,
        nextId,
        column_formats,
        is_dashboard: Boolean(s.is_dashboard),
        dashboard_payload: s.dashboard_payload || null,
        headerRowIdx: Number.isInteger(s.headerRowIdx) ? s.headerRowIdx : 0,
        startColIdx: Number.isInteger(s.startColIdx) ? s.startColIdx : 0,
        undo: [],
        redo: [],
      });
    }
    if (!imported.size) {
      imported.set("Sheet1", { name: "Sheet1", columns: ["Column 1"], rows: [], nextId: 1, column_formats: Object.create(null), undo: [], redo: [] });
    }
    store.sheets = imported;
    store.filename = snap.filename || "Excel Live Workbook";
    store.source_url = null;
    store.provider = "excel_live";
    store.loaded_at = new Date().toISOString().slice(0, 19).replace("T", " ");
    store.dirty = false;
    return overview();
  }

  function exportWorkbookSnapshot() {
    return {
      filename: store.filename || "Excel Live Workbook",
      sheets: Array.from(store.sheets.values()).map((sh) => ({
        name: sh.name,
        columns: [...sh.columns],
        column_formats: sh.column_formats ? JSON.parse(JSON.stringify(sh.column_formats)) : {},
        is_dashboard: Boolean(sh.is_dashboard),
        dashboard_payload: sh.dashboard_payload ? JSON.parse(JSON.stringify(sh.dashboard_payload)) : null,
        headerRowIdx: Number.isInteger(sh.headerRowIdx) ? sh.headerRowIdx : 0,
        startColIdx: Number.isInteger(sh.startColIdx) ? sh.startColIdx : 0,
        rows: sh.rows.map((r) => ({ _id: r._id, values: { ...r.values } })),
      })),
    };
  }

  // Handle virtual REST API calls in pure browser mode
  const READONLY_API_RE = /(\/query|\/smart-dashboard|\/cross-analytics|\/pivot|\/chart|\/columns\/format\/preview|\/api\/history|\/api\/auth\/|\/api\/templates)(\?|$)/;

  async function handleApi(path, options = {}) {
    const method = (options.method || "GET").toUpperCase();
    const res = await handleApiCore(path, options);
    if (
      method !== "GET" &&
      !READONLY_API_RE.test(path) &&
      (path !== "/api/smart/compare-sheets" || (res && res.saved_sheet_name))
    ) {
      notifyMutation(path);
    }
    return res;
  }

  async function handleApiCore(path, options = {}) {
    const method = (options.method || "GET").toUpperCase();
    const body = options.body instanceof FormData
      ? options.body
      : typeof options.body === "string"
        ? JSON.parse(options.body)
        : options.body || {};

    if (path === "/api/workbook/cross-analytics" && ["GET", "POST"].includes(method)) return analytics.computeCrossAnalytics(store, body);
    if (path === "/api/dashboards/save-as-sheet" && method === "POST") return analytics.saveDashboardAsSheet(store, body);
    if (path === "/api/workbook/refresh" && method === "POST") {
      return store.source_url ? handleApi("/api/workbook/load-url", { method, body: { url: store.source_url } }) : overview();
    }
    if (path === "/api/history/delete" && method === "POST") {
      const items = JSON.parse(localStorage.getItem("ep_browser_history") || "[]").filter(item => item.url !== body.url);
      localStorage.setItem("ep_browser_history", JSON.stringify(items));
      return { items };
    }
    if (path === "/api/workbook") return overview();
    if (path === "/api/history") return { items: JSON.parse(localStorage.getItem("ep_browser_history") || "[]") };
    if (path === "/api/auth/graph/status") return { connected: false, flow_status: "idle", msal_available: false };
    if (path === "/api/workbook/load-demo") return loadDemo();
    if (path.startsWith("/api/templates")) {
      const qIdx = path.indexOf("?");
      const params = new URLSearchParams(qIdx >= 0 ? path.slice(qIdx + 1) : "");
      return { items: getTemplatesList(params.get("lang") || document.documentElement.lang || "ar") };
    }
    if (path === "/api/workbook/load-template" && method === "POST") {
      return loadTemplate(body.template_id, body.lang || document.documentElement.lang || "ar");
    }

    if (path === "/api/workbook/upload" && body instanceof FormData) {
      const file = body.get("file");
      const buf = await file.arrayBuffer();
      return parseArrayBuffer(buf, file.name, null, "upload");
    }

    if (path === "/api/workbook/load-url") {
      const url = (body.url || "").trim();
      let fetchUrl = url;
      const gsMatch = url.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
      if (gsMatch) fetchUrl = `https://docs.google.com/spreadsheets/d/${gsMatch[1]}/export?format=xlsx`;
      else if (url.includes("sharepoint.com") && !url.includes("download=1")) {
        fetchUrl = url + (url.includes("?") ? "&download=1" : "?download=1");
      }
      try {
        const resp = await fetch(fetchUrl);
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const buf = await resp.arrayBuffer();
        return await parseArrayBuffer(buf, "linked_workbook.xlsx", url, "link");
      } catch {
        throw new Error(
          document.documentElement.lang === "ar"
            ? "في النسخة السحابية يمنع المتصفح (CORS) سحب بعض روابط OneDrive مباشرة. الحل السريع بـ 5 ثوانٍ: افتح الرابط وحمّل الملف ثم اسحبه وأفلته هنا مباشرة، أو شغّل الإضافة داخل برنامج Excel نفسه!"
            : "Browser CORS restricts fetching some OneDrive links directly in cloud-only mode. Download the .xlsx file and drag-and-drop it right onto this page, or run the Desktop/Add-in mode!"
        );
      }
    }

    if (path === "/api/sheets" && method === "POST") {
      const name = requestedName(body.name);
      const cols = body.columns?.length ? body.columns.map(c => String(c).trim()) : ["Column 1", "Column 2"];
      if (cols.some(c => !c) || new Set(cols).size !== cols.length) throw new Error("Invalid or duplicate column name");
      store.sheets.set(name, { name, columns: cols, rows: [], nextId: 1, undo: [], redo: [] });
      store.dirty = true;
      return overview();
    }

    let m = path.match(/^\/api\/sheets\/([^/]+)\/rename$/);
    if (m) {
      const oldN = decodeURIComponent(m[1]);
      const sh = store.sheets.get(oldN);
      const newN = requestedName(body.new_name, oldN);
      if (!sh || !newN) throw new Error("Invalid sheet");
      const entries = Array.from(store.sheets.entries()).map(([k, v]) => (k === oldN ? [newN, { ...v, name: newN }] : [k, v]));
      store.sheets = new Map(entries);
      if (newN !== oldN) store.dirty = true;
      return overview();
    }

    m = path.match(/^\/api\/sheets\/([^/]+)\/duplicate$/);
    if (m) {
      const src = store.sheets.get(decodeURIComponent(m[1]));
      if (!src) throw new Error("Sheet not found");
      const suffix = document.documentElement.lang === "ar" ? "(نسخة)" : "(Copy)";
      const copyName = uniqueSheetName(src.name.slice(0, 30 - suffix.length) + " " + suffix);
      store.dirty = true;
      store.sheets.set(copyName, JSON.parse(JSON.stringify({ ...src, name: copyName })));
      return overview();
    }

    m = path.match(/^\/api\/sheets\/([^/]+)$/);
    if (m && method === "DELETE") {
      if (store.sheets.size <= 1) throw new Error("Cannot delete last sheet");
      if (!store.sheets.delete(decodeURIComponent(m[1]))) throw new Error("Sheet not found");
      store.dirty = true;
      return overview();
    }

    if (path === "/api/smart/compare-sheets" && method === "POST") {
      const sa = store.sheets.get(body.sheet_a);
      const sb = store.sheets.get(body.sheet_b);
      if (!sa || !sb) throw new Error("Select two valid sheets to compare.");
      const useAr = /[\u0600-\u06FF]/.test(sa.name + sb.name + body.key_a);
      const mapA = new Map(), mapB = new Map(), rawKey = new Map(), order = [];
      sa.rows.forEach((r) => {
        const raw = r.values[body.key_a];
        const nk = normKey(raw);
        if (nk && !mapA.has(nk)) { mapA.set(nk, r.values); rawKey.set(nk, raw); order.push(nk); }
      });
      sb.rows.forEach((r) => {
        const raw = r.values[body.key_b];
        const nk = normKey(raw);
        if (nk && !mapB.has(nk)) {
          mapB.set(nk, r.values);
          if (!rawKey.has(nk)) { rawKey.set(nk, raw); order.push(nk); }
        }
      });
      const hasVals = Boolean(body.val_a && sa.columns.includes(body.val_a) && body.val_b && sb.columns.includes(body.val_b));
      const colKey = body.key_a === body.key_b ? body.key_a : `${body.key_a} / ${body.key_b}`;
      const colStatus = useAr ? "نتيجة المطابقة" : "Match Status";
      const colVa = hasVals ? `${body.val_a} (${sa.name})` : null;
      let colVb = hasVals ? `${body.val_b} (${sb.name})` : null;
      if (colVa && colVa === colVb) colVb = `${colVb} [2]`;
      const colDiff = useAr ? "الفرق (Δ)" : "Difference (Δ)";
      const outCols = hasVals ? [colKey, colStatus, colVa, colVb, colDiff] : [colKey, colStatus];

      let exact_matches = 0, mismatches = 0, only_in_a = 0, only_in_b = 0, nextId = 1;
      const outRows = [];
      for (const nk of order) {
        const inA = mapA.has(nk), inB = mapB.has(nk);
        const va = inA && hasVals ? mapA.get(nk)[body.val_a] ?? "" : "";
        const vb = inB && hasVals ? mapB.get(nk)[body.val_b] ?? "" : "";
        let diffVal = "", statusTxt = "";
        if (inA && inB) {
          let same = true;
          if (hasVals) {
            const na = toNum(va), nb = toNum(vb);
            const eps = Math.max(Number(body.tolerance || 0) || 0, 1e-9);
            if (na !== null && nb !== null) {
              const d = Number((na - nb).toFixed(4));
              same = Math.abs(d) <= eps;
              diffVal = Math.abs(d) < 1e-9 ? 0 : d;
            } else {
              same = String(va).trim().toLowerCase() === String(vb).trim().toLowerCase();
              diffVal = same ? "" : `${va} ≠ ${vb}`;
            }
          }
          if (same) {
            exact_matches += 1;
            if (body.only_differences) continue;
            statusTxt = useAr ? "متطابق" : "Matched";
          } else {
            mismatches += 1;
            statusTxt = useAr ? "اختلاف في القيمة" : "Value Mismatch";
          }
        } else if (inA) {
          only_in_a += 1;
          statusTxt = useAr ? `موجود في (${sa.name}) فقط` : `Only in ${sa.name}`;
        } else {
          only_in_b += 1;
          statusTxt = useAr ? `موجود في (${sb.name}) فقط` : `Only in ${sb.name}`;
        }
        const values = { [colKey]: rawKey.get(nk), [colStatus]: statusTxt };
        if (hasVals) { values[colVa] = va; values[colVb] = vb; values[colDiff] = diffVal; }
        outRows.push({ _id: nextId++, values });
      }
      const createdName = uniqueSheetName(body.new_sheet_name || (useAr ? `مطابقة_${sa.name}_${sb.name}` : `Compare_${sa.name}_${sb.name}`));
      store.sheets.set(createdName, { name: createdName, columns: outCols, rows: outRows, nextId, undo: [], redo: [] });
      store.dirty = true;
      return {
        new_sheet_name: createdName,
        exact_matches,
        mismatches,
        only_in_a,
        only_in_b,
        total_compared: exact_matches + mismatches + only_in_a + only_in_b,
        workbook: overview(),
      };
    }

    if (path === "/api/smart/append-sheets" && method === "POST") {
      const selected = (body.sheet_names || []).map((n) => store.sheets.get(n)).filter(Boolean);
      if (selected.length < 2) throw new Error("Select at least 2 sheets to append/stack.");
      const useAr = selected.some((s) => /[\u0600-\u06FF]/.test(s.name));
      const includeSource = body.include_source_col !== false;
      let srcCol = (body.source_col_name || (useAr ? "مصدر الشيت" : "Source Sheet")).trim();
      let mergedCols = [];
      if ((body.align_mode || "union").toLowerCase() === "intersection") {
        let shared = new Set(selected[0].columns);
        for (const s of selected.slice(1)) {
          const sSet = new Set(s.columns);
          shared = new Set([...shared].filter((c) => sSet.has(c)));
        }
        mergedCols = selected[0].columns.filter((c) => shared.has(c));
        if (!mergedCols.length) throw new Error("Selected sheets have no common columns in intersection mode.");
      } else {
        const seen = new Set();
        for (const s of selected) {
          for (const c of s.columns) {
            if (!seen.has(c)) { seen.add(c); mergedCols.push(c); }
          }
        }
      }
      let finalCols = [...mergedCols];
      if (includeSource) {
        let cand = srcCol, idx = 2;
        while (finalCols.includes(cand)) cand = `${srcCol} (${idx++})`;
        srcCol = cand;
        finalCols = [srcCol, ...finalCols];
      }
      const outRows = [];
      let nextId = 1;
      for (const s of selected) {
        for (const r of s.rows) {
          const vals = Object.create(null);
          mergedCols.forEach((c) => (vals[c] = r.values[c] ?? ""));
          if (includeSource) vals[srcCol] = s.name;
          outRows.push({ _id: nextId++, values: vals });
        }
      }
      const createdName = uniqueSheetName(body.new_sheet_name || (useAr ? "دمج_الشيتات" : "Appended_Sheets"));
      store.sheets.set(createdName, { name: createdName, columns: finalCols, rows: outRows, nextId, undo: [], redo: [] });
      store.dirty = true;
      return {
        new_sheet_name: createdName,
        total_rows: outRows.length,
        merged_sheets_count: selected.length,
        columns_count: finalCols.length,
        workbook: overview(),
      };
    }

    m = path.match(/^\/api\/sheet\/([^/]+)\/(.+)$/);
    if (m) {
      const sh = store.sheets.get(decodeURIComponent(m[1]));
      if (!sh) throw new Error("Sheet not found");
      const sub = m[2];

      if (sub === "smart-dashboard" && method === "POST") return analytics.computeSmartDashboard(sh, body);
      if (sub === "columns/format/preview" && method === "POST") {
        if (!sh.columns.includes(body.column)) throw new Error("Column not found");
        return formats.previewColumnFormat(sh.rows, body.column, body.format, body);
      }
      if (sub === "columns/format" && method === "POST") return formatColumns(sh, body);

      if (sub === "query") {
        const rows = filterAndSortRows(sh, body);
        const types = sheetSummary(sh).column_types;
        const filtered_totals = {};
        sh.columns.forEach((c) => {
          if (numericType(types[c])) {
            const nums = rows.map((r) => toNum(r.values[c])).filter((n) => n !== null);
            if (nums.length) {
              const s = nums.reduce((a, b) => a + b, 0);
              filtered_totals[c] = { sum: s, avg: s / nums.length, min: minimum(nums), max: maximum(nums), count: nums.length };
            }
          }
        });
        const ps = body.page_size || 50;
        const total_pages = Math.max(1, Math.ceil(rows.length / ps));
        const page = Math.min(Math.max(1, body.page || 1), total_pages);
        return {
          sheet: sheetSummary(sh),
          total_rows: sh.rows.length,
          filtered_rows: rows.length,
          page,
          page_size: ps,
          total_pages,
          rows: rows.slice((page - 1) * ps, page * ps),
          filtered_totals,
        };
      }

      if (sub === "rows" && method === "POST") {
        pushUndo(sh);
        const vals = Object.create(null);
        sh.columns.forEach((c) => (vals[c] = coerce(body.values?.[c] ?? "")));
        const row = { _id: sh.nextId++, values: vals };
        sh.rows.push(row);
        store.dirty = true;
        return { row, workbook: overview() };
      }

      if (sub === "paste" && method === "POST") {
        const incomingRows = Array.isArray(body.rows) ? body.rows : [];
        const rawNewCols = Array.isArray(body.new_columns) ? body.new_columns : [];
        const replaceExisting = Boolean(body.replace_existing);
        const existingSet = new Set(sh.columns);
        const addedCols = [];
        for (const rc of rawNewCols) {
          const clean = String(rc || "").trim();
          if (!clean || existingSet.has(clean)) continue;
          addedCols.push(clean);
          existingSet.add(clean);
        }
        if (!incomingRows.length && !addedCols.length && !replaceExisting) {
          return { added_rows: 0, added_columns: [], sheet: sheetSummary(sh), workbook: overview() };
        }
        pushUndo(sh);
        if (addedCols.length) {
          addedCols.forEach((c) => sh.columns.push(c));
          if (!replaceExisting) {
            sh.rows.forEach((r) => addedCols.forEach((c) => (r.values[c] = "")));
          }
        }
        if (replaceExisting) {
          sh.rows = [];
        }
        for (const rawRow of incomingRows) {
          const vals = Object.create(null);
          sh.columns.forEach((c) => (vals[c] = coerce(rawRow && typeof rawRow === "object" ? rawRow[c] ?? "" : "")));
          sh.rows.push({ _id: sh.nextId++, values: vals });
        }
        store.dirty = true;
        return {
          added_rows: incomingRows.length,
          added_columns: addedCols,
          sheet: sheetSummary(sh),
          workbook: overview(),
        };
      }

      if (sub === "rows/delete") {
        const set = new Set(body.row_ids || []), kept = sh.rows.filter(r => !set.has(r._id));
        const deleted = sh.rows.length - kept.length;
        if (deleted) { pushUndo(sh); sh.rows = kept; }
        return { deleted, workbook: overview() };
      }

      const rm = sub.match(/^rows\/(\d+)(?:\/(.+))?$/);
      if (rm) {
        const id = Number(rm[1]);
        const action = rm[2];
        const idx = sh.rows.findIndex((r) => r._id === id);
        if (idx < 0) throw new Error("Row not found");
        if ((!action && method === "PUT") || action === "cell") {
          if (action && !sh.columns.includes(body.column)) throw new Error("Column not found");
          const input = action ? { [body.column]: body.value } : body.values || {};
          const values = Object.fromEntries(sh.columns.filter(c => Object.hasOwn(input, c)).map(c => [c, coerce(input[c])]));
          if (Object.entries(values).some(([c, v]) => sh.rows[idx].values[c] !== v)) {
            pushUndo(sh);
            sh.rows[idx].values = { ...sh.rows[idx].values, ...values };
          }
          return { row: sh.rows[idx] };
        }
        if (action === "duplicate") {
          pushUndo(sh);
          const clone = { _id: sh.nextId++, values: { ...sh.rows[idx].values } };
          sh.rows.splice(idx + 1, 0, clone);
          return { row: clone, workbook: overview() };
        }
      }

      if (sub === "columns" && method === "POST") {
        const name = (body.name || "").trim();
        if (!name || sh.columns.includes(name)) throw new Error("Invalid or existing column");
        const calculate = body.formula ? compileFormula(body.formula, sh.columns) : null;
        const computed = calculate ? sh.rows.map(r => calculate(r.values)) : null;
        pushUndo(sh);
        sh.columns.push(name);
        sh.rows.forEach((r, i) => (r.values[name] = computed ? computed[i] : coerce(body.default_value ?? "")));
        return { sheet: sheetSummary(sh), workbook: overview() };
      }

      if (sub === "columns/rename") {
        const old = body.old_name, name = String(body.new_name ?? "").trim(), index = sh.columns.indexOf(old);
        if (index < 0 || !name || sh.columns.some(c => c !== old && c.toLowerCase() === name.toLowerCase())) throw new Error("Invalid or duplicate column name");
        if (name !== old) {
          pushUndo(sh);
          sh.columns[index] = name;
          for (const row of sh.rows) {
            Object.defineProperty(row.values, name, { value: row.values[old], writable: true, enumerable: true, configurable: true });
            delete row.values[old];
          }
          if (Object.hasOwn(sh.column_formats || {}, old)) {
            sh.column_formats = { ...sh.column_formats, [name]: sh.column_formats[old] };
            delete sh.column_formats[old];
          }
        }
        return { sheet: sheetSummary(sh), workbook: overview() };
      }

      if (sub === "columns/delete") {
        if (!sh.columns.includes(body.name)) throw new Error("Column not found");
        if (sh.columns.length <= 1) throw new Error("Cannot delete last column");
        pushUndo(sh);
        sh.columns = sh.columns.filter((c) => c !== body.name);
        sh.rows.forEach((r) => delete r.values[body.name]);
        if (sh.column_formats) delete sh.column_formats[body.name];
        return { sheet: sheetSummary(sh), workbook: overview() };
      }

      if (sub === "tools/find-replace") {
        if (typeof body.find_text !== "string" || !body.find_text.length) throw new Error("Find text is required");
        const rx = new RegExp(body.find_text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), body.match_case ? "g" : "gi");
        const cols = body.column ? [body.column] : sh.columns;
        const replaced_cells = updateCells(sh, cols, old => {
          const text = String(old ?? ""), replaced = text.replace(rx, () => body.replace_text ?? "");
          return replaced === text ? old : coerce(replaced);
        });
        return { replaced_cells };
      }

      if (sub === "tools/remove-duplicates") {
        const cols = body.columns?.length ? body.columns : sh.columns;
        if (cols.some(c => !sh.columns.includes(c))) throw new Error("Column not found");
        const seen = new Set();
        const kept = sh.rows.filter(r => {
          const key = JSON.stringify(cols.map(c => String(r.values[c] ?? "").trim().toLowerCase()));
          if (seen.has(key)) return false;
          seen.add(key);
          return true;
        });
        const removed_rows = sh.rows.length - kept.length;
        if (removed_rows) { pushUndo(sh); sh.rows = kept; }
        return { removed_rows, remaining_rows: kept.length, workbook: overview() };
      }

      if (sub === "tools/trim") {
        return { cleaned_cells: updateCells(sh, sh.columns, v => typeof v === "string" ? v.replace(/\s+/g, " ").trim() : v) };
      }

      if (sub === "tools/fill-empty") {
        const fill = coerce(body.fill_value);
        return { filled_cells: updateCells(sh, [body.column], v => blank(v) ? fill : v) };
      }

      if (sub === "undo" || sub === "redo") {
        const history = sh[sub], changed = history.length > 0;
        if (changed) {
          sh[sub === "undo" ? "redo" : "undo"].push(snapshot(sh));
          Object.assign(sh, JSON.parse(history.pop()));
          store.dirty = true;
        }
        return { [sub === "undo" ? "undone" : "redone"]: changed, sheet: sheetSummary(sh), workbook: overview() };
      }

      if (sub === "analytics") {
        const types = sheetSummary(sh).column_types;
        let filled = 0;
        const kpis = [], profiles = [];
        sh.columns.forEach((c) => {
          const ne = sh.rows.map((r) => r.values[c]).filter((v) => v !== "" && v != null);
          filled += ne.length;
          const freq = Object.create(null);
          ne.forEach((v) => (freq[v] = (freq[v] || 0) + 1));
          const top_values = Object.entries(freq).sort((a, b) => b[1] - a[1]).slice(0, 5).map(([value, count]) => ({ value, count }));
          const nums = numericType(types[c]) ? ne.map(toNum).filter((n) => n !== null) : [];
          const sum = nums.length ? nums.reduce((a, b) => a + b, 0) : null;
          const avg = nums.length ? sum / nums.length : null;
          const min = nums.length ? minimum(nums) : null;
          const max = nums.length ? maximum(nums) : null;
          nums.sort((a, b) => a - b);
          const mid = Math.floor(nums.length / 2);
          const median = nums.length ? (nums[mid] + nums[Math.floor((nums.length - 1) / 2)]) / 2 : null;
          const agg = types[c] === "percentage" || /%|٪|rate\b|percent|ratio|discount|pct|margin|هامش|خصم|نسبة|معدل/i.test(c) ? "avg" : "sum";
          if (sum !== null) kpis.push({ column: c, sum, avg, min, max, median, count: nums.length, agg, is_rate: agg === "avg", format: sh.column_formats?.[c] || null, value: agg === "avg" ? avg : sum });
          profiles.push({
            column: c,
            type: types[c],
            non_empty: ne.length,
            empty: sh.rows.length - ne.length,
            completeness_pct: sh.rows.length ? Number(((ne.length / sh.rows.length) * 100).toFixed(1)) : 0,
            unique_count: Object.keys(freq).length,
            top_values,
            median,
            sum,
            avg,
            min,
            max,
          });
        });
        kpis.sort((a, b) => Number(a.is_rate) - Number(b.is_rate));
        const totalCells = sh.rows.length * sh.columns.length;
        return {
          sheet_name: sh.name,
          row_count: sh.rows.length,
          col_count: sh.columns.length,
          completeness_pct: totalCells ? Number(((filled / totalCells) * 100).toFixed(1)) : 100,
          kpis,
          profiles,
        };
      }

      if (sub === "pivot") {
        const agg = body.agg || "count";
        if (!sh.columns.includes(body.group_by) || !["count", "sum", "avg", "min", "max"].includes(agg) ||
            (agg !== "count" && !sh.columns.includes(body.value_col))) throw new Error("Invalid pivot columns or aggregation");
        const groups = new Map();
        sh.rows.forEach((r) => {
          const raw = r.values[body.group_by];
          const k = raw !== "" && raw != null ? String(raw).trim() : "(فارغ / Empty)";
          if (!groups.has(k)) groups.set(k, { cnt: 0, nums: [] });
          const g = groups.get(k);
          g.cnt += 1;
          if (agg !== "count" && body.value_col) {
            const n = toNum(r.values[body.value_col]);
            if (n !== null) g.nums.push(n);
          }
        });
        const items = [];
        for (const [label, g] of groups.entries()) {
          let val = g.cnt;
          if (agg !== "count") {
            val = !g.nums.length ? 0
              : agg === "sum" ? g.nums.reduce((a, b) => a + b, 0)
              : agg === "avg" ? g.nums.reduce((a, b) => a + b, 0) / g.nums.length
              : agg === "max" ? maximum(g.nums) : minimum(g.nums);
          }
          items.push({ label, value: Number(val.toFixed(4)), row_count: g.cnt });
        }
        items.sort((a, b) => b.value - a.value);
        const grand = ["sum", "count"].includes(agg) ? items.reduce((s, x) => s + x.value, 0) : null;
        items.forEach((it) => (it.share_pct = grand ? Number(((it.value / grand) * 100).toFixed(1)) : null));
        const sliced = body.limit === 0 ? items : items.slice(0, body.limit || 25);
        return { grand_total: grand, total_groups: items.length, sheet_name: sh.name, group_by: body.group_by, value_col: body.value_col, agg: agg, items: sliced };
      }

      if (sub === "smart/lookup") {
        const tgt = store.sheets.get(body.target_sheet);
        if (!tgt) throw new Error("Target lookup sheet not found");
        const colsToPull = (body.pull_columns || []).filter((c) => tgt.columns.includes(c));
        if (!colsToPull.length) throw new Error("Select at least one column to pull");

        const useLast = (body.match_strategy || "first").toLowerCase() === "last";
        const lmap = new Map();
        tgt.rows.forEach((r) => {
          const k = normKey(r.values[body.target_key]);
          if (k && (useLast || !lmap.has(k))) lmap.set(k, r.values);
        });
        const fallback = coerce(body.not_found_value ?? "");
        const existing = new Set(sh.columns);
        const colMapping = colsToPull.map((col) => {
          let out = existing.has(col) ? `${col} (${tgt.name})` : col;
          let i = 2;
          while (existing.has(out)) out = `${col} (${tgt.name} ${i++})`;
          existing.add(out);
          return [col, out];
        });

        let matched = 0, unmatched = 0, resultName = sh.name;
        if (body.mode === "in_place") {
          pushUndo(sh);
          colMapping.forEach(([, out]) => sh.columns.push(out));
          sh.rows.forEach((r) => {
            const hit = lmap.get(normKey(r.values[body.source_key]));
            if (hit) { matched += 1; colMapping.forEach(([orig, out]) => (r.values[out] = hit[orig] ?? fallback)); }
            else { unmatched += 1; colMapping.forEach(([, out]) => (r.values[out] = fallback)); }
          });
          store.dirty = true;
        } else {
          resultName = uniqueSheetName(body.new_sheet_name || `${sh.name} + ${tgt.name}`);
          const mergedCols = [...sh.columns, ...colMapping.map(([, out]) => out)];
          const mergedRows = sh.rows.map((r, idx) => {
            const vals = { ...r.values };
            const hit = lmap.get(normKey(vals[body.source_key]));
            if (hit) { matched += 1; colMapping.forEach(([orig, out]) => (vals[out] = hit[orig] ?? fallback)); }
            else { unmatched += 1; colMapping.forEach(([, out]) => (vals[out] = fallback)); }
            return { _id: idx + 1, values: vals };
          });
          store.sheets.set(resultName, { name: resultName, columns: mergedCols, rows: mergedRows, nextId: mergedRows.length + 1, undo: [], redo: [] });
          store.dirty = true;
        }
        return {
          target_sheet_name: resultName,
          matched_rows: matched,
          unmatched_rows: unmatched,
          total_rows: matched + unmatched,
          added_columns: colMapping.map(([, out]) => out),
          workbook: overview(),
        };
      }

      if (sub === "smart/filter-to-sheet") {
        const matched = filterAndSortRows(sh, body);
        const selCols = (body.columns || sh.columns).filter((c) => sh.columns.includes(c));
        const finalCols = selCols.length ? selCols : [...sh.columns];
        const createdName = uniqueSheetName(body.new_sheet_name || `تصفية_${sh.name}`);
        const outRows = matched.map((r, idx) => {
          const vals = Object.create(null);
          finalCols.forEach((c) => (vals[c] = r.values[c] ?? ""));
          return { _id: idx + 1, values: vals };
        });
        store.sheets.set(createdName, { name: createdName, columns: finalCols, rows: outRows, nextId: outRows.length + 1, undo: [], redo: [] });
        store.dirty = true;
        return { new_sheet_name: createdName, extracted_rows: outRows.length, total_source_rows: sh.rows.length, workbook: overview() };
      }

      if (sub === "smart/rollup") {
        const det = store.sheets.get(body.detail_sheet);
        if (!det) throw new Error("Detail sheet not found");
        const agg = (body.agg || "sum").toLowerCase();
        const buckets = new Map(), counts = new Map();
        det.rows.forEach((r) => {
          if (body.condition_col && det.columns.includes(body.condition_col) && String(body.condition_val ?? "").trim() !== "") {
            if (!matchSingleFilter(r.values[body.condition_col], { op: body.condition_op || "equals", value: body.condition_val })) return;
          }
          const nk = normKey(r.values[body.detail_key]);
          if (!nk) return;
          counts.set(nk, (counts.get(nk) || 0) + 1);
          if (agg !== "count" && body.value_col) {
            const n = toNum(r.values[body.value_col]);
            if (n !== null) {
              if (!buckets.has(nk)) buckets.set(nk, []);
              buckets.get(nk).push(n);
            }
          }
        });
        const baseCol = (body.result_col_name || `${agg.toUpperCase()}(${body.value_col || det.name})`).trim();
        let outCol = baseCol, ci = 2;
        while (sh.columns.includes(outCol)) outCol = `${baseCol} (${ci++})`;

        const calcKey = (nk) => {
          if (!nk || !counts.has(nk)) return 0;
          if (agg === "count") return counts.get(nk);
          const nums = buckets.get(nk) || [];
          if (!nums.length) return 0;
          const v = agg === "sum" ? nums.reduce((a, b) => a + b, 0)
            : agg === "avg" ? nums.reduce((a, b) => a + b, 0) / nums.length
            : agg === "min" ? minimum(nums) : maximum(nums);
          return Number.isInteger(v) ? v : Number(v.toFixed(2));
        };

        let targetName = sh.name;
        if (body.mode === "new_sheet") {
          targetName = uniqueSheetName(body.new_sheet_name || `ملخص_${sh.name}`);
          const newCols = [...sh.columns, outCol];
          const newRows = sh.rows.map((r, idx) => ({ _id: idx + 1, values: { ...r.values, [outCol]: calcKey(normKey(r.values[body.source_key])) } }));
          store.sheets.set(targetName, { name: targetName, columns: newCols, rows: newRows, nextId: newRows.length + 1, undo: [], redo: [] });
        } else {
          pushUndo(sh);
          sh.columns.push(outCol);
          sh.rows.forEach((r) => (r.values[outCol] = calcKey(normKey(r.values[body.source_key]))));
        }
        store.dirty = true;
        return { target_sheet_name: targetName, result_column: outCol, workbook: overview() };
      }

      if (sub === "smart/transform") {
        if (body.action === "split") {
          const delim = body.delimiter !== "" ? body.delimiter : " ";
          const partsList = sh.rows.map((r) => String(r.values[body.column] ?? "").split(delim));
          const maxP = Math.max(2, Math.min(6, partsList.reduce((max, p) => Math.max(max, p.length), 2)));
          pushUndo(sh);
          const newCols = [];
          for (let i = 1; i <= maxP; i++) {
            let c = `${body.column} (${i})`, k = 2;
            while (sh.columns.includes(c)) c = `${body.column} (${i}_${k++})`;
            sh.columns.push(c);
            newCols.push(c);
          }
          sh.rows.forEach((r, rIdx) => newCols.forEach((c, cIdx) => (r.values[c] = coerce((partsList[rIdx][cIdx] || "").trim()))));
          store.dirty = true;
          return { added_columns: newCols, workbook: overview() };
        }
        if (body.action === "combine") {
          const cols = (body.columns || []).filter((c) => sh.columns.includes(c));
          if (cols.length < 2) throw new Error("Select at least 2 columns");
          let outName = (body.new_column_name || cols.join(" + ")).trim();
          if (sh.columns.includes(outName)) outName = `${outName} (2)`;
          pushUndo(sh);
          sh.columns.push(outName);
          sh.rows.forEach((r) => (r.values[outName] = cols.map((c) => String(r.values[c] ?? "").trim()).filter(Boolean).join(body.separator ?? " - ")));
          store.dirty = true;
          return { added_columns: [outName], workbook: overview() };
        }
      }

      if (sub === "smart/split-sheet") {
        const groupCol = body.group_col;
        if (!groupCol || !sh.columns.includes(groupCol)) throw new Error("Select a valid column to split by.");
        const useAr = /[\u0600-\u06FF]/.test(sh.name + groupCol);
        const limit = Math.max(1, Math.min(Number(body.max_sheets || 20) || 20, 40));
        const includeEmpty = Boolean(body.include_empty);
        const emptyLabel = useAr ? "فارغ" : "Empty";
        const groups = new Map();
        const order = [];
        for (const r of sh.rows) {
          const raw = r.values[groupCol];
          let key = raw !== null && raw !== undefined && raw !== "" ? String(raw).trim() : "";
          if (!key) {
            if (!includeEmpty) continue;
            key = emptyLabel;
          }
          if (!groups.has(key)) { groups.set(key, []); order.push(key); }
          groups.get(key).push(r);
        }
        if (!order.length) throw new Error("No non-empty groups found in the selected column.");
        const prefix = (body.prefix || "").trim();
        const created = [];
        for (const key of order.slice(0, limit)) {
          const base = prefix ? `${prefix}_${key}` : key;
          const sName = uniqueSheetName(base);
          const rowsCopy = groups.get(key).map((r, idx) => ({ _id: idx + 1, values: { ...r.values } }));
          store.sheets.set(sName, { name: sName, columns: [...sh.columns], rows: rowsCopy, nextId: rowsCopy.length + 1, undo: [], redo: [] });
          created.push(sName);
        }
        store.dirty = true;
        return {
          created_sheets: created,
          total_created: created.length,
          skipped_groups: Math.max(0, order.length - limit),
          workbook: overview(),
        };
      }

      if (sub === "smart/conditional-rules") {
        const validRules = (body.rules || []).filter((r) => r && sh.columns.includes(r.column) && String(r.label ?? "").trim() !== "");
        if (!validRules.length) throw new Error("Define at least one valid rule with a column and output label.");
        const useAr = /[\u0600-\u06FF]/.test(sh.name);
        const baseCol = (body.result_col_name || (useAr ? "التصنيف الذكي" : "Smart Category")).trim();
        let outCol = baseCol, ci = 2;
        while (sh.columns.includes(outCol)) outCol = `${baseCol} (${ci++})`;
        const fallback = coerce(body.default_value ?? "");
        let matched = 0, fallbacks = 0;
        const evalRow = (vals) => {
          for (const rule of validRules) {
            if (matchSingleFilter(vals[rule.column], rule)) {
              matched += 1;
              return coerce(rule.label);
            }
          }
          fallbacks += 1;
          return fallback;
        };
        let targetName = sh.name;
        if (body.mode === "new_sheet") {
          targetName = uniqueSheetName(body.new_sheet_name || (useAr ? `تصنيف_${sh.name}` : `Tagged_${sh.name}`));
          const newCols = [...sh.columns, outCol];
          const newRows = sh.rows.map((r, idx) => ({ _id: idx + 1, values: { ...r.values, [outCol]: evalRow(r.values) } }));
          store.sheets.set(targetName, { name: targetName, columns: newCols, rows: newRows, nextId: newRows.length + 1, undo: [], redo: [] });
        } else {
          pushUndo(sh);
          sh.columns.push(outCol);
          sh.rows.forEach((r) => (r.values[outCol] = evalRow(r.values)));
        }
        store.dirty = true;
        return {
          target_sheet_name: targetName,
          result_column: outCol,
          matched_rows: matched,
          fallback_rows: fallbacks,
          workbook: overview(),
        };
      }
    }

    throw new Error(`Unsupported browser-mode endpoint: ${path}`);
  }

  return {
    DEMO_SHEETS,
    getTemplatesList,
    handleApi,
    triggerExport,
    triggerTemplateExport,
    importWorkbookSnapshot,
    exportWorkbookSnapshot,
    onMutation,
  };
})();
