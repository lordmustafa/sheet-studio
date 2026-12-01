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

  let sheetJsLoaded = false;
  async function ensureSheetJS() {
    if (window.XLSX) return window.XLSX;
    if (sheetJsLoaded) return window.XLSX;
    await new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
      s.onload = resolve;
      s.onerror = () => reject(new Error("Could not load Excel parser library. Check your internet connection."));
      document.head.appendChild(s);
    });
    sheetJsLoaded = true;
    return window.XLSX;
  }

  function toNum(v) {
    if (v === null || v === undefined || typeof v === "boolean" || v === "") return null;
    if (typeof v === "number") return Number.isFinite(v) ? v : null;
    const rawStr = String(v).trim();
    if (/^0\d+$/.test(rawStr)) return null;
    const cleaned = String(v)
      .replace(/[,٬$€£]/g, "")
      .replace(/[٠-٩]/g, (d) => "٠١٢٣٤٥٦٧٨٩".indexOf(d))
      .replace(/٫/g, ".")
      .replace(/%$/, "")
      .trim();
    if (!cleaned) return null;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : null;
  }

  function coerce(v) {
    if (v === null || v === undefined) return "";
    if (typeof v === "number" || typeof v === "boolean") return v;
    const s = String(v).trim();
    if (!s) return "";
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

  function inferTypes(sheet) {
    const types = {};
    const sample = sheet.rows.slice(0, 250);
    for (const col of sheet.columns) {
      const nonEmpty = sample.map((r) => r.values[col]).filter((v) => v !== "" && v != null);
      if (!nonEmpty.length) { types[col] = "text"; continue; }
      const numCnt = nonEmpty.filter((v) => toNum(v) !== null).length;
      const dateCnt = nonEmpty.filter((v) => /^\d{4}-\d{2}-\d{2}/.test(String(v))).length;
      const emailCnt = nonEmpty.filter((v) => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(v))).length;
      if (numCnt / nonEmpty.length >= 0.8) types[col] = "number";
      else if (dateCnt / nonEmpty.length >= 0.8) types[col] = "date";
      else if (emailCnt / nonEmpty.length >= 0.8) types[col] = "email";
      else types[col] = "text";
    }
    return types;
  }

  function sheetSummary(sheet) {
    const colTypes = inferTypes(sheet);
    const numCols = sheet.columns.filter((c) => colTypes[c] === "number");
    const textCols = sheet.columns.filter((c) => !["number", "email"].includes(colTypes[c]));
    let recGroup = textCols[0] || sheet.columns[0] || null;
    for (const col of textCols) {
      const u = new Set(sheet.rows.map((r) => String(r.values[col] ?? "").trim()).filter(Boolean)).size;
      if (u >= 2 && u <= Math.min(15, Math.max(2, sheet.rows.length - 1))) { recGroup = col; break; }
    }
    const sampleValues = {};
    const uniqueCounts = {};
    for (const col of sheet.columns) {
      const seen = [];
      const seenSet = new Set();
      for (const r of sheet.rows) {
        const raw = r.values[col];
        if (raw === "" || raw === null || raw === undefined) continue;
        const sval = String(raw).trim();
        if (!sval) continue;
        if (!seenSet.has(sval)) {
          seenSet.add(sval);
          if (seen.length < 12) seen.push(sval);
        }
      }
      sampleValues[col] = seen;
      uniqueCounts[col] = seenSet.size;
    }
    const sampleRow = sheet.rows.length ? { ...sheet.rows[0].values } : {};
    return {
      name: sheet.name,
      row_count: sheet.rows.length,
      col_count: sheet.columns.length,
      columns: [...sheet.columns],
      column_types: colTypes,
      numeric_columns: numCols,
      recommended_group_col: recGroup,
      recommended_value_col: numCols.length ? numCols[numCols.length - 1] : null,
      sample_values: sampleValues,
      unique_counts: uniqueCounts,
      sample_row: sampleRow,
      can_undo: sheet.undo.length > 0,
      can_redo: sheet.redo.length > 0,
    };
  }

  function overview() {
    const list = Array.from(store.sheets.values()).map(sheetSummary);
    return {
      loaded: list.length > 0,
      filename: store.filename,
      source_url: store.source_url,
      provider: store.provider,
      loaded_at: store.loaded_at,
      dirty: store.dirty,
      can_push_graph: false,
      sheet_count: list.length,
      total_rows: list.reduce((s, x) => s + x.row_count, 0),
      total_cells: list.reduce((s, x) => s + x.row_count * x.col_count, 0),
      sheets: list,
    };
  }

  function pushUndo(sheet) {
    sheet.undo.push(JSON.stringify({ columns: sheet.columns, rows: sheet.rows }));
    if (sheet.undo.length > 25) sheet.undo.shift();
    sheet.redo = [];
  }

  function buildSheetFromGrid(name, grid) {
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
    const width = Math.max(hdr.length, ...raw.slice(hIdx).map((r) => r.length), 1);
    const seen = {};
    const columns = [];
    for (let i = 0; i < width; i++) {
      let b = hdr[i] != null && String(hdr[i]).trim() !== "" ? String(hdr[i]).trim() : `Column ${i + 1}`;
      if (seen[b]) { seen[b] += 1; b = `${b} (${seen[b]})`; } else seen[b] = 1;
      columns.push(b);
    }
    let nextId = 1;
    const rows = [];
    for (let r = hIdx + 1; r < raw.length; r++) {
      if (raw[r].every((c) => c == null || String(c).trim() === "")) continue;
      const values = {};
      columns.forEach((col, cIdx) => {
        const v = raw[r][cIdx];
        values[col] = v == null ? "" : coerce(v);
      });
      rows.push({ _id: nextId++, values });
    }
    return { name, columns, rows, nextId, undo: [], redo: [] };
  }

  async function parseArrayBuffer(buf, filename, sourceUrl = null, provider = "browser") {
    const XLSX = await ensureSheetJS();
    const wb = XLSX.read(buf, { type: "array", cellDates: true });
    store.sheets.clear();
    wb.SheetNames.forEach((sName) => {
      const ws = wb.Sheets[sName];
      const grid = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: "" });
      store.sheets.set(sName, buildSheetFromGrid(sName, grid));
    });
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

  function uniqueSheetName(base) {
    const clean = String(base || "Sheet").replace(/[\[\]:*?/\\]/g, "_").trim().slice(0, 28) || "Sheet";
    let cand = clean;
    let i = 2;
    while (store.sheets.has(cand)) cand = `${clean.slice(0, 24)}_${i++}`;
    return cand;
  }

  function matchSingleFilter(val, f) {
    const s = String(val ?? "");
    const t = String(f.value ?? "");
    const op = f.op || "contains";
    if (op === "empty") return !s.trim();
    if (op === "not_empty") return Boolean(s.trim());
    if (op === "contains") return s.toLowerCase().includes(t.toLowerCase());
    if (op === "not_contains") return !s.toLowerCase().includes(t.toLowerCase());
    if (op === "in_list") {
      const items = t.split(/[,،|]/).map((x) => x.trim().toLowerCase()).filter(Boolean);
      return !items.length || items.includes(s.trim().toLowerCase());
    }
    if (op === "between") {
      const t2 = String(f.value2 ?? "");
      const nv = toNum(s), n1 = toNum(t), n2 = toNum(t2);
      if (nv !== null && n1 !== null && n2 !== null) {
        return nv >= Math.min(n1, n2) && nv <= Math.max(n1, n2);
      }
      return s >= t && s <= t2;
    }
    const n1 = toNum(s), n2 = toNum(t);
    if (op === "equals") return n1 !== null && n2 !== null ? Math.abs(n1 - n2) < 1e-9 : s.trim().toLowerCase() === t.trim().toLowerCase();
    if (op === "not_equals") return n1 !== null && n2 !== null ? Math.abs(n1 - n2) >= 1e-9 : s.trim().toLowerCase() !== t.trim().toLowerCase();
    if (n1 !== null && n2 !== null) {
      if (op === "gt") return n1 > n2;
      if (op === "gte") return n1 >= n2;
      if (op === "lt") return n1 < n2;
      if (op === "lte") return n1 <= n2;
    }
    if (op === "gt") return s > t;
    if (op === "gte") return s >= t;
    if (op === "lt") return s < t;
    if (op === "lte") return s <= t;
    return true;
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
        const an = toNum(a.values[sort_by]), bn = toNum(b.values[sort_by]);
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

  function evalFormula(formula, rowValues, columns) {
    let expr = formula.trim().replace(/^=/, "");
    expr = expr.replace(/\[([^\]]+)\]/g, (_, col) => {
      const c = col.trim();
      if (!columns.includes(c)) throw new Error(`Unknown column [${c}]`);
      const n = toNum(rowValues[c]);
      return n !== null ? String(n) : "0";
    });
    expr = expr
      .replace(/\bround\s*\(/gi, "__round(")
      .replace(/\babs\s*\(/gi, "Math.abs(")
      .replace(/\bmin\s*\(/gi, "Math.min(")
      .replace(/\bmax\s*\(/gi, "Math.max(");
    if (!/^[0-9+\-*/().,_\sMathroundbsminx]+$/.test(expr)) {
      throw new Error("Unsupported formula characters");
    }
    const fn = new Function(
      "__round",
      `"use strict"; return (${expr});`
    );
    const res = fn((v, d = 0) => {
      const factor = Math.pow(10, Math.max(0, Math.trunc(Number(d) || 0)));
      return Math.round(Number(v) * factor) / factor;
    });
    return Number.isFinite(res) ? Number(res.toFixed(4)) : 0;
  }

  async function triggerExport(fmt, sheetName = null) {
    const XLSX = await ensureSheetJS();
    if (!sheetName) {
      const wb = XLSX.utils.book_new();
      for (const sh of store.sheets.values()) {
        const aoa = [sh.columns, ...sh.rows.map((r) => sh.columns.map((c) => r.values[c] ?? ""))];
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), sh.name.slice(0, 31));
      }
      XLSX.writeFile(wb, `${(store.filename || "workbook").replace(/\.[^.]+$/, "")}_updated.xlsx`);
      return;
    }
    const sh = store.sheets.get(sheetName);
    if (!sh) return;
    if (fmt === "xlsx") {
      const wb = XLSX.utils.book_new();
      const aoa = [sh.columns, ...sh.rows.map((r) => sh.columns.map((c) => r.values[c] ?? ""))];
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), sh.name.slice(0, 31));
      XLSX.writeFile(wb, `${sh.name}.xlsx`);
    } else if (fmt === "csv") {
      const lines = [
        sh.columns.join(","),
        ...sh.rows.map((r) => sh.columns.map((c) => `"${String(r.values[c] ?? "").replace(/"/g, '""')}"`).join(",")),
      ];
      const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = `${sh.name}.csv`;
      a.click();
    } else if (fmt === "json") {
      const blob = new Blob([JSON.stringify(sh.rows.map((r) => r.values), null, 2)], { type: "application/json" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = `${sh.name}.json`;
      a.click();
    }
  }

  // Handle virtual REST API calls in pure browser mode
  async function handleApi(path, options = {}) {
    const method = (options.method || "GET").toUpperCase();
    const body = options.body instanceof FormData
      ? options.body
      : typeof options.body === "string"
        ? JSON.parse(options.body)
        : options.body || {};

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
      const name = (body.name || "").trim();
      if (!name || store.sheets.has(name)) throw new Error("Invalid or duplicate sheet name");
      const cols = (body.columns || []).length ? body.columns : ["Column 1", "Column 2"];
      store.sheets.set(name, { name, columns: cols, rows: [], nextId: 1, undo: [], redo: [] });
      store.dirty = true;
      return overview();
    }

    let m = path.match(/^\/api\/sheets\/([^/]+)\/rename$/);
    if (m) {
      const oldN = decodeURIComponent(m[1]);
      const sh = store.sheets.get(oldN);
      const newN = (body.new_name || "").trim();
      if (!sh || !newN) throw new Error("Invalid sheet");
      const entries = Array.from(store.sheets.entries()).map(([k, v]) => (k === oldN ? [newN, { ...v, name: newN }] : [k, v]));
      store.sheets = new Map(entries);
      return overview();
    }

    m = path.match(/^\/api\/sheets\/([^/]+)\/duplicate$/);
    if (m) {
      const src = store.sheets.get(decodeURIComponent(m[1]));
      const suffix = document.documentElement.lang === "ar" ? "(نسخة)" : "(Copy)";
      let copyName = `${src.name} ${suffix}`;
      let n = 2;
      while (store.sheets.has(copyName)) {
        copyName = `${src.name} ${suffix} ${n++}`;
      }
      store.sheets.set(copyName, JSON.parse(JSON.stringify({ ...src, name: copyName })));
      return overview();
    }

    m = path.match(/^\/api\/sheets\/([^/]+)$/);
    if (m && method === "DELETE") {
      if (store.sheets.size <= 1) throw new Error("Cannot delete last sheet");
      store.sheets.delete(decodeURIComponent(m[1]));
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
          const vals = {};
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

      if (sub === "query") {
        const rows = filterAndSortRows(sh, body);
        const types = inferTypes(sh);
        const filtered_totals = {};
        sh.columns.forEach((c) => {
          if (types[c] === "number") {
            const nums = rows.map((r) => toNum(r.values[c])).filter((n) => n !== null);
            if (nums.length) {
              const s = nums.reduce((a, b) => a + b, 0);
              filtered_totals[c] = { sum: s, avg: s / nums.length, min: Math.min(...nums), max: Math.max(...nums), count: nums.length };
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
        const vals = {};
        sh.columns.forEach((c) => (vals[c] = coerce(body.values?.[c] ?? "")));
        const row = { _id: sh.nextId++, values: vals };
        sh.rows.push(row);
        store.dirty = true;
        return { row, workbook: overview() };
      }

      if (sub === "rows/delete") {
        pushUndo(sh);
        const set = new Set(body.row_ids || []);
        sh.rows = sh.rows.filter((r) => !set.has(r._id));
        store.dirty = true;
        return { deleted: set.size, workbook: overview() };
      }

      const rm = sub.match(/^rows\/(\d+)(?:\/(.+))?$/);
      if (rm) {
        const id = Number(rm[1]);
        const action = rm[2];
        const idx = sh.rows.findIndex((r) => r._id === id);
        if (idx < 0) throw new Error("Row not found");
        pushUndo(sh);
        if (!action && method === "PUT") {
          sh.columns.forEach((c) => { if (c in body.values) sh.rows[idx].values[c] = coerce(body.values[c]); });
          return { row: sh.rows[idx] };
        }
        if (action === "cell") {
          sh.rows[idx].values[body.column] = coerce(body.value);
          return { row: sh.rows[idx] };
        }
        if (action === "duplicate") {
          const clone = { _id: sh.nextId++, values: { ...sh.rows[idx].values } };
          sh.rows.splice(idx + 1, 0, clone);
          return { row: clone, workbook: overview() };
        }
      }

      if (sub === "columns" && method === "POST") {
        const name = (body.name || "").trim();
        if (!name || sh.columns.includes(name)) throw new Error("Invalid or existing column");
        const computed = body.formula ? sh.rows.map((r) => evalFormula(body.formula, r.values, sh.columns)) : null;
        pushUndo(sh);
        sh.columns.push(name);
        sh.rows.forEach((r, i) => (r.values[name] = computed ? computed[i] : coerce(body.default_value ?? "")));
        return { sheet: sheetSummary(sh), workbook: overview() };
      }

      if (sub === "columns/rename") {
        pushUndo(sh);
        const i = sh.columns.indexOf(body.old_name);
        if (i >= 0) {
          sh.columns[i] = body.new_name.trim();
          sh.rows.forEach((r) => { r.values[sh.columns[i]] = r.values[body.old_name]; delete r.values[body.old_name]; });
        }
        return { sheet: sheetSummary(sh), workbook: overview() };
      }

      if (sub === "columns/delete") {
        if (sh.columns.length <= 1) throw new Error("Cannot delete last column");
        pushUndo(sh);
        sh.columns = sh.columns.filter((c) => c !== body.name);
        sh.rows.forEach((r) => delete r.values[body.name]);
        return { sheet: sheetSummary(sh), workbook: overview() };
      }

      if (sub === "tools/find-replace") {
        pushUndo(sh);
        const rx = new RegExp(body.find_text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi");
        let cnt = 0;
        const cols = body.column ? [body.column] : sh.columns;
        sh.rows.forEach((r) => cols.forEach((c) => {
          const s = String(r.values[c] ?? "");
          if (rx.test(s)) { r.values[c] = coerce(s.replace(rx, body.replace_text)); cnt += 1; }
        }));
        return { replaced_cells: cnt };
      }

      if (sub === "tools/remove-duplicates") {
        pushUndo(sh);
        const seen = new Set();
        const before = sh.rows.length;
        sh.rows = sh.rows.filter((r) => {
          const k = sh.columns.map((c) => String(r.values[c] ?? "").trim().toLowerCase()).join("||");
          if (seen.has(k)) return false;
          seen.add(k);
          return true;
        });
        return { removed_rows: before - sh.rows.length, workbook: overview() };
      }

      if (sub === "tools/trim") {
        pushUndo(sh);
        let cnt = 0;
        sh.rows.forEach((r) => sh.columns.forEach((c) => {
          if (typeof r.values[c] === "string") {
            const cl = r.values[c].replace(/\s+/g, " ").trim();
            if (cl !== r.values[c]) { r.values[c] = cl; cnt += 1; }
          }
        }));
        return { cleaned_cells: cnt };
      }

      if (sub === "tools/fill-empty") {
        pushUndo(sh);
        let cnt = 0;
        sh.rows.forEach((r) => { if (r.values[body.column] === "" || r.values[body.column] == null) { r.values[body.column] = coerce(body.fill_value); cnt += 1; } });
        return { filled_cells: cnt };
      }

      if (sub === "undo") {
        if (sh.undo.length) {
          sh.redo.push(JSON.stringify({ columns: sh.columns, rows: sh.rows }));
          const snap = JSON.parse(sh.undo.pop());
          sh.columns = snap.columns; sh.rows = snap.rows;
        }
        return { undone: true, sheet: sheetSummary(sh), workbook: overview() };
      }

      if (sub === "redo") {
        if (sh.redo.length) {
          sh.undo.push(JSON.stringify({ columns: sh.columns, rows: sh.rows }));
          const snap = JSON.parse(sh.redo.pop());
          sh.columns = snap.columns; sh.rows = snap.rows;
        }
        return { redone: true, sheet: sheetSummary(sh), workbook: overview() };
      }

      if (sub === "analytics") {
        const types = inferTypes(sh);
        let filled = 0;
        const kpis = [], profiles = [];
        sh.columns.forEach((c) => {
          const ne = sh.rows.map((r) => r.values[c]).filter((v) => v !== "" && v != null);
          filled += ne.length;
          const freq = {};
          ne.forEach((v) => (freq[v] = (freq[v] || 0) + 1));
          const top_values = Object.entries(freq).sort((a, b) => b[1] - a[1]).slice(0, 5).map(([value, count]) => ({ value, count }));
          const nums = types[c] === "number" ? ne.map(toNum).filter((n) => n !== null) : [];
          const sum = nums.length ? nums.reduce((a, b) => a + b, 0) : null;
          const avg = nums.length ? sum / nums.length : null;
          const min = nums.length ? Math.min(...nums) : null;
          const max = nums.length ? Math.max(...nums) : null;
          if (sum !== null) kpis.push({ column: c, sum, avg, min, max, count: nums.length });
          profiles.push({
            column: c,
            type: types[c],
            non_empty: ne.length,
            empty: sh.rows.length - ne.length,
            completeness_pct: sh.rows.length ? Number(((ne.length / sh.rows.length) * 100).toFixed(1)) : 0,
            unique_count: Object.keys(freq).length,
            top_values,
            sum,
            avg,
            min,
            max,
          });
        });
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
        const groups = new Map();
        sh.rows.forEach((r) => {
          const raw = r.values[body.group_by];
          const k = raw !== "" && raw != null ? String(raw).trim() : "(فارغ / Empty)";
          if (!groups.has(k)) groups.set(k, { cnt: 0, nums: [] });
          const g = groups.get(k);
          g.cnt += 1;
          if (body.agg !== "count" && body.value_col) {
            const n = toNum(r.values[body.value_col]);
            if (n !== null) g.nums.push(n);
          }
        });
        const items = [];
        for (const [label, g] of groups.entries()) {
          let val = g.cnt;
          if (body.agg !== "count") {
            val = !g.nums.length ? 0
              : body.agg === "sum" ? g.nums.reduce((a, b) => a + b, 0)
              : body.agg === "avg" ? g.nums.reduce((a, b) => a + b, 0) / g.nums.length
              : body.agg === "max" ? Math.max(...g.nums) : Math.min(...g.nums);
          }
          items.push({ label, value: Number(val.toFixed(4)), row_count: g.cnt });
        }
        items.sort((a, b) => b.value - a.value);
        const sliced = items.slice(0, body.limit || 25);
        const grand = ["sum", "count"].includes(body.agg) ? sliced.reduce((s, x) => s + x.value, 0) : null;
        sliced.forEach((it) => (it.share_pct = grand ? Number(((it.value / grand) * 100).toFixed(1)) : null));
        return { sheet_name: sh.name, group_by: body.group_by, value_col: body.value_col, agg: body.agg, items: sliced };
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
          const vals = {};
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
            : agg === "min" ? Math.min(...nums) : Math.max(...nums);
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
          const maxP = Math.max(2, Math.min(6, Math.max(...partsList.map((p) => p.length), 2)));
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

  return { DEMO_SHEETS, getTemplatesList, handleApi, triggerExport, triggerTemplateExport };
})();
