import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";

const moduleWindow = {};
const moduleCache = new Map();
function loadBrowserModule(filename) {
  const key = filename.replace(/^\.\//, "");
  if (moduleCache.has(key)) return moduleCache.get(key);
  const mod = { exports: {} };
  const code = readFileSync(new URL("../../frontend/js/" + key, import.meta.url), "utf8");
  const fn = new Function("module", "exports", "require", "window", code);
  fn(mod, mod.exports, loadBrowserModule, moduleWindow);
  moduleCache.set(key, mod.exports);
  return mod.exports;
}

const format = loadBrowserModule("format_utils.js");
const analytics = loadBrowserModule("browser_analytics.js");

const source = file => readFileSync(new URL("../../frontend/js/" + file + ".js", import.meta.url), "utf8");
const scripts = Object.fromEntries(["format_utils", "browser_analytics", "browser_engine", "charts", "office_adapter"].map(name => [name, source(name)]));
const plain = value => JSON.parse(JSON.stringify(value));
const makeSheet = (name, columns, grid) => ({ name, columns, rows: grid.map((row, i) => ({
  _id: i + 1, values: Object.fromEntries(columns.map((c, j) => [c, row[j]])),
})), undo: [], redo: [] });
const orders = makeSheet("Orders", ["Customer ID", "City", "Amount", "Tax Rate", "Date", "Units"], [
  ["A", "Baghdad", 10, .1, "2026-01-01", 1], ["A", "Baghdad", 20, .2, "2026-01-02", 2],
  ["B", "Basra", 30, .3, "2026-01-03", 3], ["C", "Basra", 40, .4, "2026-02-01", 4],
  ["Z", "Erbil", 1000, .5, "2026-03-01", 100], ["Z", "Erbil", 5, .6, "", .5],
]);
const customers = makeSheet("Customers", ["ID", "City"], [["A", "Baghdad"], ["B", "Basra"], ["C", "Erbil"]]);
const makeStore = () => ({ sheets: new Map([["Orders", structuredClone(orders)], ["Customers", structuredClone(customers)]]), dirty: false });

function engine(grid = [["a", "b"], ["x", 1], ["y", 2]]) {
  const memory = new Map(), downloads = [], blobs = [];
  const window = { DEMO_WORKBOOK_SHEETS: [{ name: "Data", columns: grid[0], rows: grid.slice(1) }] };
  const context = vm.createContext({ window, FormData, Blob, setTimeout, URLSearchParams, Date,
    URL: { createObjectURL(blob) { blobs.push(blob); return "blob:download"; }, revokeObjectURL() {} },
    localStorage: { getItem: k => memory.get(k), setItem: (k, v) => memory.set(k, v) },
    document: { documentElement: { lang: "en" }, createElement(kind) {
      assert.equal(kind, "a", "CSV and JSON exports must work offline");
      return { click() { downloads.push(this.download); } };
    } },
  });
  for (const name of ["format_utils", "browser_analytics", "browser_engine"]) vm.runInContext(scripts[name], context);
  const api = (path, body, method = body === undefined ? "GET" : "POST") => window.BrowserWorkbookEngine.handleApi(path, { method, body });
  const sheet = (sub, body = {}) => api("/api/sheet/Data/" + sub, body);
  return { window, context, api, sheet, blobs, downloads, memory, load: () => api("/api/workbook/load-demo", {}) };
}

test("format module exposes the frozen types, presets and a strict numeric parser", () => {
  assert.deepEqual(format.TYPES, ["text", "number", "integer", "currency", "percentage", "date", "datetime", "boolean"]);
  assert.equal(format.CURRENCY_PRESETS.length, 6);
  for (const [raw, n] of [["١٬٢٣٤٫٥ د.ع", 1234.5], ["(£1,250.05)", -1250.05], ["-ر.س 20", -20],
    ["۳٫۵٪", 3.5], ["1.25E2", 125], ["12,345,678", 12345678], ["$0.05", .05], [0, 0]]) assert.equal(format.parseNumber(raw), n, String(raw));
  for (const raw of ["٠٧٧١٢٣٤٥", "001234", "5,4", "12,34,567", "1,,000", "", "USD-20", "1/2", "0xff", "%", true, NaN, Infinity]) {
    assert.equal(format.parseNumber(raw), null, String(raw));
  }
});

test("type conversion, dates, negative styles, percent scales and Excel masks", () => {
  for (const [raw, spec, expected] of [
    [50, { type: "percentage" }, .5], [.5, { type: "percentage" }, .5], [-15, { type: "percentage" }, -.15],
    [150, { type: "percentage", percent_scale: "fraction" }, 150], [.5, { type: "percentage", percent_scale: "whole" }, .005],
    ["٠٫٥٪", { type: "percentage", percent_scale: "fraction" }, .005], [" ٠١ ", { type: "text" }, "٠١"],
    ["نعم", { type: "boolean" }, true], ["off", { type: "boolean" }, false], [2.5, { type: "integer" }, 2],
    ["٢٩/٠٢/٢٠٢٤", { type: "date" }, "2024-02-29"], [45292, { type: "date" }, "2024-01-01"],
    ["12/31/2024 4:05", { type: "datetime" }, "2024-12-31 04:05"],
  ]) assert.equal(format.coerceValue(raw, spec).value, expected);
  for (const raw of ["2023-02-29", "2024-01-32", "31/14/2025", "2026-01-01 24:01"]) assert.equal(format.coerceValue(raw, { type: "date" }).ok, false);
  assert.equal(format.formatCellValue(-1234.5, { type: "currency", currency_position: "suffix", currency_symbol: "د.ع", negative_style: "parens" }), "(1,234.50 د.ع)");
  assert.equal(format.formatCellValue(2, { type: "percentage", percent_scale: "whole" }), "2.00%");
  assert.equal(format.formatCellValue(false, { type: "boolean" }, "ar"), "لا");
  assert.equal(format.formatCellValue("2026-04-01", { type: "date", date_format: "DD/MM/YYYY" }), "01/04/2026");
  assert.equal(format.getExcelNumFmt({ type: "currency" }), '"$"#,##0.00');
  assert.equal(format.getExcelNumFmt({ type: "number", decimals: 1, thousands: false, negative_style: "parens" }), "0.0;(0.0)");
  assert.equal(format.getExcelNumFmt({ type: "datetime", date_format: "DD/MM/YYYY" }), "dd/mm/yyyy hh:mm");
});

test("preview reports row IDs, failures, unchanged workbook and converted display values", () => {
  const rows = [{ _id: 7, values: { Cost: "$1,200" } }, { _id: 12, values: { Cost: "oops" } }, { _id: 15, values: { Cost: "" } }];
  const p = format.previewColumnFormat(rows, "Cost", { type: "currency" }, { on_error: "blank" });
  assert.deepEqual([p.total_rows, p.non_empty_rows, p.convertible_count, p.failed_count], [3, 2, 1, 1]);
  assert.deepEqual(p.failed_samples, [{ row_id: 12, raw: "oops", reason: "Not a valid number" }]);
  assert.deepEqual(p.samples[0], { row_id: 7, before: "$1,200", after_raw: 1200, after_display: "$1,200.00", ok: true });
  assert.equal(p.samples[1].after_raw, "");
  assert.equal(rows[1].values.Cost, "oops");
});

test("format preview and batch apply support metadata, undo, redo, rename and duplicate", async () => {
  const e = engine(); await e.load();
  assert.equal((await e.sheet("undo")).undone, false);
  const req = { column: "b", format: { type: "currency" } };
  assert.equal((await e.sheet("columns/format/preview", req)).convertible_count, 2);
  assert.equal((await e.api("/api/workbook")).dirty, false);
  await assert.rejects(e.sheet("columns/format", { columns: [req, { column: "unknown", format: { type: "text" } }] }));
  assert.equal((await e.api("/api/workbook")).dirty, false);
  const applied = await e.sheet("columns/format", { columns: [req, { column: "a", format: { type: "text" } }] });
  assert.equal(applied.converted_count, 4);
  assert.equal(applied.sheet.column_types.b, "currency");
  assert.equal(applied.workbook.dirty, true);
  assert.equal((await e.sheet("undo")).sheet.column_formats.b, undefined);
  assert.equal((await e.sheet("redo")).sheet.column_formats.b.type, "currency");
  assert.equal((await e.sheet("redo")).redone, false);
  await e.sheet("columns/rename", { old_name: "b", new_name: " b " });
  assert.equal((await e.sheet("query")).rows[0].values.b, 1);
  for (const name of [" ", "a", "A"]) await assert.rejects(e.sheet("columns/rename", { old_name: "b", new_name: name }));
  const renamed = await e.sheet("columns/rename", { old_name: "b", new_name: "Cost" });
  assert.equal(renamed.sheet.column_formats.Cost.type, "currency");
  assert.equal(renamed.sheet.column_formats.b, undefined);
  const dup = await e.api("/api/sheets/Data/duplicate", {});
  assert.equal(dup.sheets[1].column_formats.Cost.type, "currency");
  assert.equal((await e.sheet("undo")).sheet.column_formats.b.type, "currency");
});

test("worksheet creation and rename enforce Excel-safe names and case-insensitive uniqueness", async () => {
  const e = engine(); await e.load();
  await assert.rejects(e.api("/api/sheets", { name: "data" }));
  const name = (await e.api("/api/sheets", { name: "[]:*?/\\" + "z".repeat(36) })).sheets[1].name;
  assert.equal(name.length, 31); assert.ok(name.startsWith("_______"));
  await assert.rejects(e.api("/api/sheets/Data/rename", { new_name: name.toUpperCase() }));
  const renamed = await e.api("/api/sheets/Data/rename", { new_name: "dAtA" });
  assert.equal(renamed.sheet_count, 2); assert.equal(renamed.sheets[0].name, "dAtA");
});

test("find/replace honors case and treats replacement and search text literally", async () => {
  const e = engine([["a", "b"], ["Match", "MATCH"], ["Match", "Match"], ["M.tch", "other"]]); await e.load();
  await assert.rejects(e.sheet("tools/find-replace", { find_text: "" }));
  assert.equal((await e.sheet("tools/find-replace", { find_text: "Match", replace_text: "$&", match_case: true })).replaced_cells, 3);
  assert.equal((await e.sheet("query")).rows[0].values.a, "$&");
  assert.equal((await e.sheet("query")).rows[0].values.b, "MATCH");
  assert.equal((await e.sheet("tools/find-replace", { find_text: "m.tch", replace_text: "$1" })).replaced_cells, 1);
  assert.equal((await e.sheet("query")).rows[2].values.a, "$1");
});

test("duplicate removal uses selected columns and collision-free tuples", async () => {
  const e = engine([["a", "b", "c"], ["a||b", "c", 1], ["a", "b||c", 2], ["A", "b||c", 3]]);
  await e.load();
  assert.equal((await e.sheet("tools/remove-duplicates", { columns: ["a", "b"] })).removed_rows, 1);
  assert.deepEqual(plain((await e.sheet("query")).rows.map(r => r.values.c)), [1, 2]);
});

test("calculated columns follow arithmetic precedence and reject invalid expressions atomically", async () => {
  const e = engine(); await e.load();
  for (const [i, [formula, expected]] of [
    ["-2**2 + 2**3**2", 508], ["round(abs(-3.25) + min(3, [b]) * max(1,2), 1)", 5.2],
    ["(-5 // 2) * 10 + (-5 % 2)", -29], ["2**-2", .25], ["4/(2-2)", 0],
  ].entries()) {
    await e.sheet("columns", { name: "calc" + i, formula });
    assert.equal((await e.sheet("query")).rows[0].values["calc" + i], expected);
  }
  for (const formula of ["unknown(1)", "1 +", "abs(1,2)", "[missing]", "1 2", "(5", "1; 2"]) {
    await assert.rejects(e.sheet("columns", { name: "bad", formula }));
  }
  assert.ok(!(await e.sheet("query")).sheet.columns.includes("bad"));
  assert.doesNotMatch(scripts.browser_engine, /new\s+Function\b|\beval\s*\(/);
});

test("pivot totals and shares include groups outside the display limit", async () => {
  const e = engine([["a", "b"], ["x", 20], ["y", 30], ["x", 10], ["z", 40]]); await e.load();
  const p = await e.sheet("pivot", { group_by: "a", value_col: "b", agg: "sum", limit: 1 });
  assert.equal(p.grand_total, 100); assert.equal(p.total_groups, 3);
  assert.deepEqual(plain(p.items), [{ label: "z", value: 40, row_count: 1, share_pct: 40 }]);
});

test("blank-last typed sort, median, rate KPIs, mutation flags and history", async () => {
  const e = engine([["a", "Rate"], ["first", 3], ["xx", ""], ["third", 20], ["", "  "], ["fifth", 1]]); await e.load();
  const q = await e.sheet("query", { sort_by: "Rate", sort_dir: "desc" });
  assert.deepEqual(plain(q.rows.slice(0, 3).map(r => r.values.Rate)), [20, 3, 1]);
  const stats = await e.sheet("analytics");
  assert.equal(stats.profiles[1].median, 3);
  assert.equal(stats.kpis[0].agg, "avg"); assert.equal(stats.kpis[0].value, 8);
  await e.sheet("rows/1/cell", { column: "a", value: "updated" });
  assert.equal((await e.api("/api/workbook/refresh", {})).dirty, true);
  e.memory.set("ep_browser_history", JSON.stringify([{ url: "a" }, { url: "b" }]));
  assert.deepEqual(plain(await e.api("/api/history/delete", { url: "a" })), { items: [{ url: "b" }] });
});

test("workbook upload is atomic when a later worksheet fails", async () => {
  const e = engine(); const before = await e.load();
  e.window.XLSX = { read: () => ({ SheetNames: ["New", "Bad"], Sheets: { New: 1, Bad: 2 } }),
    utils: { sheet_to_json(ws) { if (ws === 2) throw Error("Invalid worksheet"); return [["Column"], [1]]; } } };
  const form = new FormData(); form.append("file", new Blob(["sample"]), "sample.xlsx");
  await assert.rejects(e.api("/api/workbook/upload", form), /Invalid worksheet/);
  assert.deepEqual(plain(await e.api("/api/workbook")), plain(before));
});

test("CSV and JSON download without SheetJS, preserving quotes, headers, multiline text and numeric negatives", async () => {
  const e = engine([['a,"b"', "=bad"], ['x,"q"\nnext', " \t=1"], [-3, "@code"]]); await e.load();
  await e.window.BrowserWorkbookEngine.triggerExport("csv", "Data");
  const csv = await e.blobs[0].text();
  assert.equal(csv, '"a,""b""","\'=bad"\r\n"x,""q""\nnext","\' \t=1"\r\n"-3","\'@code"');
  await e.window.BrowserWorkbookEngine.triggerExport("json", "Data");
  assert.equal(JSON.parse(await e.blobs[1].text())[1]["=bad"], "@code");
});

test("XLSX writer receives native cells, masks, RTL workbook views and widths for sheet and workbook downloads", async () => {
  const e = engine([["Date", "Revenue", "Rate", "Valid"], ["2024-01-01", "$1,200", 150, "نعم"]]); await e.load();
  e.context.document.documentElement.lang = "ar";
  await e.sheet("columns/format", { columns: [
    ["Date", "date"], ["Revenue", "currency"], ["Rate", "percentage"], ["Valid", "boolean"],
  ].map(([column, type]) => ({ column, format: { type } })) });
  let result;
  const address = ({ c, r }) => String.fromCharCode(65 + c) + (r + 1);
  e.window.XLSX = { utils: { book_new: () => ({ SheetNames: [], Sheets: {} }), encode_cell: address,
    aoa_to_sheet(grid) { return Object.fromEntries(grid.flatMap((row, r) => row.map((v, c) => [address({ c, r }), { v }]))); },
    book_append_sheet(wb, ws, name) { wb.SheetNames.push(name); wb.Sheets[name] = ws; } }, writeFile: wb => { result = wb; } };
  for (const name of ["Data", null]) {
    await e.window.BrowserWorkbookEngine.triggerExport("xlsx", name);
    assert.equal(result.Workbook.Views[0].RTL, true);
    const ws = result.Sheets.Data;
    assert.deepEqual(ws.A2, { v: 45292, z: "yyyy-mm-dd" }); assert.deepEqual(ws.B2, { v: 1200, z: '"$"#,##0.00' });
    assert.equal(ws.C2.v, 1.5); assert.equal(ws.D2.v, true); assert.equal(ws["!cols"].length, 4);
  }
});

test("cross-sheet analytics reports key direction, duplicate orphan rows, primary statistics and weighted health", () => {
  const store = makeStore();
  store.sheets.set("Saved", { ...structuredClone(orders), is_dashboard: true, name: "Saved" });
  const result = analytics.computeCrossAnalytics(store, { metric_requests: [{ sheet: "Orders", column: "Amount", agg: "median" }] });
  const { workbook_summary: s, sheets_comparison: [a], relationships } = result;
  assert.deepEqual([s.sheet_count, s.analyzed_sheets, s.total_rows, s.total_columns, s.total_cells], [3, 2, 9, 8, 42]);
  assert.equal(a.primary_metric_col, "Amount");
  assert.deepEqual([a.primary_metric_sum, a.primary_metric_avg, a.primary_metric_median, a.primary_metric_min, a.primary_metric_max], [1105, 184.1667, 25, 5, 1000]);
  assert.equal(result.metric_comparison[0].value, 25);
  const r = relationships.find(r => r.from_col === "Customer ID" && r.to_col === "ID");
  assert.deepEqual([r.from_sheet, r.to_sheet, r.matched_keys, r.overlap_pct, r.orphan_count, r.orphan_samples, r.cardinality], ["Orders", "Customers", 3, 75, 2, ["Z"], "N:1"]);
  assert.equal(s.health_score, Math.round(Object.values(s.health_breakdown).reduce((a, b) => a + b, 0)));
  assert.ok(s.health_score > 0 && s.health_score < 100);
  assert.equal(result.charts.health_radar.length, 6);
  assert.ok(result.shared_columns.some(c => c.normalized === "City"));
  assert.ok(result.insights.every(i => i.title_ar && i.title_en && i.detail_ar && i.detail_en));
  assert.equal(analytics.computeCrossAnalytics(store, { include_dashboards: true }).workbook_summary.analyzed_sheets, 3);
});

test("smart dashboard filters, faceted slicers, ranges, ranked KPIs and bilingual insights", () => {
  const all = analytics.computeSmartDashboard(orders);
  assert.equal(new Set(all.charts.map(c => c.type)).size, 4);
  assert.equal(all.kpis.find(k => k.column === "Tax Rate").agg, "avg");
  assert.equal(all.kpis.find(k => k.column === "Tax Rate").value, .35);
  assert.equal(all.numeric_slicer.max, 1000);
  assert.deepEqual(all.date_slicer, { column: "Date", min: "2026-01-01", max: "2026-03-01" });
  for (const category of ["concentration", "missing", "trend"]) {
    assert.ok(all.insights.find(i => i.category === category && i.title_en && i.detail_ar), category);
  }
  const opts = { slicers: { City: ["Baghdad"] }, filters: [{ column: "City", op: "equals", value: "Basra" }, { column: "Units", op: "gte", value: 2 }],
    filter_logic: "or", date_range: { column: "Date", from: "2026-01-02", to: "2026-02-01" }, numeric_range: { column: "Amount", min: 10, max: 30 } };
  const d = analytics.computeSmartDashboard(orders, opts);
  assert.equal(d.filtered_rows, 1); assert.equal(d.filter_ratio_pct, 16.7); assert.equal(d.kpis[1].value, 20);
  assert.deepEqual(d.slicer_defs.find(s => s.column === "City").options.map(o => [o.value, o.count, o.selected]), [["Baghdad", 1, true], ["Basra", 1, false]]);
  assert.equal(analytics.computeSmartDashboard(orders, { ...opts, filter_logic: "and" }).filtered_rows, 0);
  assert.equal(analytics.computeSmartDashboard(orders, { search: "bagHDad" }).filtered_rows, 2);
});

const chartTypes = ["bar", "hbar", "line", "area", "donut", "pie", "scatter", "stacked_bar", "grouped_bar", "histogram", "funnel", "radar"];
test("Pareto, IQR and correlation insights identify real patterns in filtered values", () => {
  const grid = Array.from({ length: 15 }, (_, i) => ["City " + i, i < 3 ? 100 : 1, i < 3 ? 200 : 2]);
  const sheet = makeSheet("Metrics", ["City", "Amount", "Units"], [...grid, ...grid]);
  const d = analytics.computeSmartDashboard(sheet);
  for (const category of ["pareto", "outliers", "correlation"]) {
    assert.ok(d.insights.some(i => i.category === category && i.detail_ar && i.detail_en && "filter_hint" in i), category);
  }
  assert.equal(analytics.computeSmartDashboard(sheet, { search: "missing city" }).insights.length, 0);
});

test("all chart specifications retain complete totals and the correct per-type payload", () => {
  const specs = chartTypes.map(type => ({ id: type, title: "Example", type, x_col: type === "scatter" || type === "histogram" ? "Units" : "City",
    y_col: "Amount", series_col: "Customer ID", agg: "sum", limit: 2 }));
  const result = analytics.computeSmartDashboard(orders, { chart_specs: specs });
  assert.deepEqual(result.charts.map(c => c.type), chartTypes);
  for (const c of result.charts) {
    assert.equal(c.title_en, "Example");
    for (const k of ["items", "labels", "series", "points", "bins"]) assert.ok(Array.isArray(c[k]));
    if (c.type === "scatter") assert.deepEqual(c.points[0], { x: 1, y: 10, label: "A", row_id: 1 });
    else if (c.type === "histogram") assert.equal(c.bins.reduce((s, b) => s + b.count, 0), orders.rows.length);
    else if (c.type.endsWith("_bar")) {
      assert.equal(c.labels.length, 2);
      assert.ok(c.series.every(s => s.values.length === 2));
    } else { assert.equal(c.grand_total, 1105); assert.equal(c.items.length, 2); }
  }
});

test("dashboard save returns a real structured sheet, protects source names and replaces existing dashboards", () => {
  const store = makeStore();
  const opts = { sheet_name: "Orders", scope: "sheet", lang: "en", dashboard_sheet_name: "Orders", replace_existing: true };
  const save = analytics.saveDashboardAsSheet(store, opts);
  assert.deepEqual(Object.keys(save).sort(), ["dashboard_sheet_name", "row_count", "widgets_count", "workbook"]);
  assert.equal(save.dashboard_sheet_name, "Orders_2"); assert.equal(save.widgets_count, 5); assert.ok(store.dirty);
  const sh = store.sheets.get(save.dashboard_sheet_name);
  assert.deepEqual(sh.columns, ["Section", "Widget / Metric", "Category / Detail", "Value", "Share / Notes"]);
  assert.equal(sh.is_dashboard, true); assert.equal(sh.rows.length, save.row_count); assert.equal(sh.dashboard_payload.snapshot.filtered_rows, 6);
  const next = analytics.saveDashboardAsSheet(store, { ...opts, dashboard_sheet_name: "ORDERS_2", search: "Basra" });
  assert.equal(next.dashboard_sheet_name, "Orders_2");
  assert.equal(store.sheets.get("Orders_2").dashboard_payload.snapshot.filtered_rows, 2);
  const cross = analytics.saveDashboardAsSheet(store, { scope: "cross_sheet", lang: "ar", dashboard_sheet_name: "؟*[]:" + "م".repeat(45) });
  assert.ok(cross.dashboard_sheet_name.length <= 31);
  assert.deepEqual(store.sheets.get(cross.dashboard_sheet_name).columns, ["القسم", "العنصر / المقياس", "التصنيف / التفاصيل", "القيمة", "النسبة / ملاحظات"]);
});

test("all new routes integrate with existing workbook and query endpoints", async () => {
  const e = engine(); await e.load();
  const path = "/api/workbook/cross-analytics";
  assert.deepEqual(plain(await e.api(path)), plain(await e.api(path, {})));
  assert.equal((await e.sheet("smart-dashboard")).filtered_rows, 2);
  const save = await e.api("/api/dashboards/save-as-sheet", { sheet_name: "Data", lang: "en" });
  const query = await e.api("/api/sheet/" + encodeURIComponent(save.dashboard_sheet_name) + "/query", {});
  assert.equal(query.sheet.is_dashboard, true); assert.equal(query.total_rows, save.row_count);
});

test("large worksheets avoid spread argument limits in import, profile, pivot and query", async () => {
  const e = engine(); const n = 140000;
  const grid = [["value"], ...Array.from({ length: n }, (_, i) => [i])];
  e.window.XLSX = { read: () => ({ SheetNames: ["Data"], Sheets: { Data: {} } }), utils: { sheet_to_json: () => grid } };
  const form = new FormData(); form.append("file", new Blob(["x"]), "large.xlsx");
  assert.equal((await e.api("/api/workbook/upload", form)).total_rows, n);
  const q = await e.sheet("query");
  assert.equal(q.filtered_totals.value.max, n - 1);
  assert.equal((await e.sheet("analytics")).profiles[0].median, (n - 1) / 2);
  assert.equal((await e.sheet("pivot", { group_by: "value", limit: 1 })).total_groups, n);
});

function chartHarness(width = 480, height = 260) {
  const nodes = [], observers = [];
  const bounds = { width, height, left: 0, top: 0 };
  function create(tag) {
    const events = new Map(), calls = [];
    const ctx = new Proxy({ measureText: s => ({ width: String(s).length * 6 }), createLinearGradient: () => ({ addColorStop() {} }) },
      { get(target, key) { return key in target ? target[key] : (...args) => calls.push({ key, args, alpha: target.globalAlpha, fill: target.fillStyle }); } });
    const el = { tag, events, calls, style: {}, children: [], textContent: "", offsetWidth: 120, offsetHeight: 26,
      set innerHTML(_) { throw Error("Chart wrote to innerHTML"); },
      getContext: () => ctx, getBoundingClientRect: () => bounds, setAttribute() {},
      addEventListener: (name, fn) => events.set(name, fn), removeEventListener: name => events.delete(name),
      replaceChildren(...values) { this.children = values; }, appendChild(child) { this.children.push(child); },
      remove() { this.removed = true; }, click() { this.clicked = true; }, toDataURL: () => "data:image/png,test",
    };
    nodes.push(el); return el;
  }
  const window = { devicePixelRatio: 2 };
  vm.runInNewContext(scripts.charts, { window, document: { documentElement: { lang: "en" }, createElement: create,
    createTextNode: textContent => ({ textContent }) }, getComputedStyle: () => ({ getPropertyValue: () => "" }),
    ResizeObserver: class { constructor(fn) { this.fn = fn; observers.push(this); } observe() {} disconnect() { this.closed = true; } },
  });
  const container = create("div"), render = opts => window.ExcelCharts.render(container, opts);
  return { render, container, nodes, observers, bounds };
}

test("chart tooltips treat stored labels and custom values as text; mixed-sign bars extend from zero", () => {
  const label = '<b data-test="literal">North</b>', results = [];
  for (const type of ["bar", "hbar"]) {
    const { render, container } = chartHarness();
    render({ type, items: [{ label, value: -.2 }, { label: "South", value: .2 }], formatValue: v => "<" + v + ">", activeLabel: label,
      onSelect: p => results.push(plain(p)) });
    const [canvas, tip] = container.children;
    const [negative, positive] = canvas.calls.filter(c => c.key === "fillRect");
    assert.equal(negative.alpha, 1); assert.ok(positive.alpha < 1);
    const [x, y, w, h] = negative.args, [px, py, pw, ph] = positive.args;
    if (type === "bar") { assert.ok(Math.abs(y - (py + ph)) < 1e-8); assert.ok(h > 70 && ph > 70); }
    else { assert.ok(Math.abs(x + w - px) < 1e-8); assert.ok(w > 110 && pw > 110); }
    const event = { clientX: x + w / 2, clientY: y + h / 2 };
    canvas.events.get("mousemove")(event);
    assert.equal(tip.children[0].textContent, label);
    assert.equal(tip.children[2].textContent, "<-0.2>");
    canvas.events.get("click")(event);
    assert.deepEqual(results.at(-1), { label, value: -.2 });
    canvas.events.get("mouseleave")(); assert.equal(tip.style.opacity, "0");
  }
});

test("every chart renders, exposes usable hit regions, resizes, exports a title and cleans up", () => {
  const charts = analytics.computeSmartDashboard(orders, { chart_specs: chartTypes.map(type => ({
    type, x_col: type === "scatter" ? "Units" : "City", y_col: "Amount", series_col: "Customer ID", agg: "sum",
  })) }).charts;
  for (const chart of charts) {
    const h = chartHarness(), selected = [];
    const api = h.render({ ...chart, onSelect: p => selected.push(plain(p)) });
    const [canvas] = h.container.children;
    assert.equal(canvas.width, 960);
    // Sample the actual renderer's hit regions instead of testing an internal geometry helper.
    for (let y = 2; y < 260 && !selected.length; y += 2) for (let x = 2; x < 480 && !selected.length; x += 2) {
      canvas.events.get("click")({ clientX: x, clientY: y });
    }
    assert.ok(selected.length, chart.type);
    if (chart.type.endsWith("_bar")) assert.equal(typeof selected[0].seriesName, "string");
    if (chart.type === "scatter") assert.equal(typeof selected[0].rowId, "number");
    if (chart.type === "histogram") assert.ok(selected[0].max >= selected[0].min);
    h.bounds.width = 300; h.observers[0].fn(); assert.equal(canvas.width, 600);
    api.downloadPng("graph.png", "Title");
    const exported = h.nodes.filter(n => n.tag === "canvas").at(-1);
    assert.ok(exported.height > canvas.height);
    assert.ok(exported.calls.some(c => c.key === "fillText" && c.args[0] === "Title"));
    assert.equal(h.nodes.at(-1).download, "graph.png");
    assert.equal(h.nodes.at(-1).clicked, true);
    api.destroy(); api.destroy();
    assert.equal(h.observers[0].closed, true); assert.equal(canvas.events.size, 0);
  }
});

test("empty pie and donut show an empty state, and the donut groups the entire tail into Other", () => {
  for (const type of ["pie", "donut"]) {
    const h = chartHarness();
    h.render({ type, items: [{ label: "zero", value: 0 }, { label: "debit", value: -2 }] });
    const drawn = h.container.children[0].calls.filter(c => c.key === "fillText").map(c => c.args[0]);
    assert.deepEqual(drawn, ["No data"]);
    h.render({ type, items: Array.from({ length: 12 }, (_, i) => ({ label: String(i), value: 1 })) });
    const labels = h.container.children[0].calls.filter(c => c.key === "fillText").map(c => c.args[0]);
    assert.ok(labels.some(s => s.includes("Other") && s.includes("25%")));
    if (type === "donut") assert.ok(labels.includes("12"));
    assert.equal(h.observers[0].closed, true);
  }
});

async function dashboardExportParts() {
  const e = engine([["Group", "Revenue", "Units"], ["A", 1, 2], ["B", 3, 8], ["C", 2, 5]]);
  await e.load();
  const title = 'O\'Brien & Co', chartTitle = 'North <South> & West';
  const spec = type => ({ type, title: chartTitle, x_col: type === "scatter" ? "Units" : "Group", y_col: "Revenue", series_col: "Units" });
  await e.api("/api/dashboards/save-as-sheet", { sheet_name: "Data", lang: "en", dashboard_sheet_name: title, chart_specs: chartTypes.map(spec) });
  const archive = new Map(), encoder = new TextEncoder(), decoder = new TextDecoder();
  const colName = c => String.fromCharCode(65 + c);
  const address = ({ c, r }) => colName(c) + (r + 1);
  const addGrid = (ws, grid, { origin }) => grid.forEach((row, r) => row.forEach((v, c) => { ws[address({ r: r + origin.r, c: c + origin.c })] = { v }; }));
  const esc = v => String(v).replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
  Object.assign(e.context, { TextEncoder, TextDecoder });
  e.window.XLSX = {
    utils: { book_new: () => ({ SheetNames: [], Sheets: {} }), encode_cell: address, encode_col: colName, decode_col: c => c.charCodeAt(0) - 65,
      aoa_to_sheet(grid) { const ws = {}; addGrid(ws, grid, { origin: { c: 0, r: 0 } }); return ws; }, sheet_add_aoa: addGrid,
      book_append_sheet(wb, ws, name) { wb.SheetNames.push(name); wb.Sheets[name] = ws; } },
    write(wb) {
      const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
      archive.set("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>');
      archive.set("xl/styles.xml", '<styleSheet xmlns="' + main + '"><fonts count="1"><font/></fonts><fills count="2"><fill><patternFill/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>');
      wb.SheetNames.forEach((name, i) => {
        const rows = new Map();
        for (const [ref, { v }] of Object.entries(wb.Sheets[name])) {
          if (ref.startsWith("!")) continue;
          const row = Number(ref.match(/\d+/)[0]);
          const cell = typeof v === "number" ? '<c r="' + ref + '"><v>' + v + '</v></c>' :
            '<c r="' + ref + '" t="inlineStr"><is><t>' + esc(v ?? "") + '</t></is></c>';
          rows.set(row, (rows.get(row) || "") + cell);
        }
        const contents = [...rows].sort(([a], [b]) => a - b).map(([r, cells]) => '<row r="' + r + '">' + cells + '</row>').join("");
        archive.set("xl/worksheets/sheet" + (i + 1) + ".xml", '<worksheet xmlns="' + main + '"><sheetData>' + contents + '</sheetData></worksheet>');
      });
      return new Uint8Array();
    },
    CFB: { read: () => archive, find: (a, path) => ({ content: encoder.encode(a.get(path.slice(1))) }),
      utils: { cfb_add: (a, path, bytes) => a.set(path, decoder.decode(bytes)) }, write: () => new Uint8Array([80, 75]) },
  };
  await e.window.BrowserWorkbookEngine.triggerExport("xlsx", title);
  return archive;
}

test("dashboard XLSX includes linked native charts, style records, source tables and escaped worksheet references", async () => {
  const entries = await dashboardExportParts(), types = entries.get("[Content_Types].xml"), ws = entries.get("xl/worksheets/sheet1.xml");
  assert.equal([...entries.keys()].filter(k => /^xl\/charts\/chart\d+\.xml$/.test(k)).length, 12);
  assert.match(ws, /<drawing .*r:id="rIdDashboard"/);
  assert.match(ws, /<c r="A1" t="inlineStr" s="1">/);
  assert.match(ws, /<c r="G1" t="inlineStr" s="1">/);
  assert.match(entries.get("xl/styles.xml"), /<cellXfs count="2">/);
  assert.match(types, /PartName="\/xl\/drawings\/drawing1.xml"/);
  for (let i = 1; i <= 12; i++) {
    const chart = entries.get("xl/charts/chart" + i + ".xml");
    assert.match(chart, /'O''Brien &amp; Co'!\$[G-Z]\$\d+/);
    assert.match(chart, /North &lt;South&gt; &amp; West/);
    assert.ok(entries.get("xl/drawings/_rels/drawing1.xml.rels").includes('Target="../charts/chart' + i + '.xml"'));
  }
  assert.match(entries.get("xl/charts/chart7.xml"), /<c:scatterChart>/);
  assert.match(entries.get("xl/charts/chart8.xml"), /<c:grouping val="stacked"\/>/);
});

function officeHost() {
  const elements = new Map(), timers = [], writes = [], loads = [];
  let ready, activated, runCount = 0, syncs = 0;
  function element() {
    const events = new Map(), classes = new Set();
    return { events, dataset: {}, style: {}, children: [], value: "", textContent: "", checked: false,
      set innerHTML(value) { this.html = value; this.children = []; }, get innerHTML() { return this.html || ""; },
      classList: { add: c => classes.add(c), remove: c => classes.delete(c), contains: c => classes.has(c),
        toggle(c, flag) { if (flag) classes.add(c); else classes.delete(c); } },
      setAttribute() {}, appendChild(child) { this.children.push(child); }, querySelectorAll: () => [],
      querySelector: key => key.startsWith("#") ? byId(key.slice(1)) : element(),
      addEventListener(name, cb) { if (!events.has(name)) events.set(name, []); events.get(name).push(cb); },
      async fire(name = "click") { for (const cb of events.get(name) || []) await cb({ target: this }); },
    };
  }
  function byId(id) { if (!elements.has(id)) elements.set(id, element()); return elements.get(id); }
  const dateSerial = 45292;
  const range = { values: [["Name", "Date", "Code", "Fill"], [" Abc  one ", dateSerial, 77, ""], ["Abc", dateSerial, 78, ""], ["ABC", dateSerial, 79, "done"]],
    numberFormat: [[], ...Array.from({ length: 3 }, () => ["General", "dd/mm/yyyy", '0 "days"', "General"])],
    text: [[], ["", "01/01/2024", "", ""], ["", "01/01/2024"], ["", "01/01/2024"]], rowIndex: 2, columnIndex: 1,
    load(props) { loads.push(...props); } };
  const worksheet = { name: "Live <A>", id: "{LIVE}", load() {}, activate() {}, getUsedRangeOrNullObject: () => range,
    getCell(row, col) { return { set values(v) { writes.push([row, col, v[0][0]]); } }; } };
  const worksheets = { items: [worksheet], load() {}, getItem: () => worksheet, getActiveWorksheet: () => worksheet,
    onActivated: { add(cb) { activated = cb; } } };
  const window = { SheetFormat: format, ExcelCharts: { render() {}, fmtNum: String },
    BrowserWorkbookEngine: { DEMO_SHEETS: [{ name: "Preview", columns: ["X"], rows: [["demo"]] }] } };
  const ctx = vm.createContext({ window, document: { createElement: element, getElementById: byId, querySelectorAll: () => [], documentElement: element() },
    localStorage: { getItem: k => k === "ep_lang" ? "en" : null, setItem() {} },
    Office: { HostType: { Excel: "Excel" }, onReady(cb) { ready = cb; } },
    Excel: { async run(cb) { runCount++; return cb({ workbook: { worksheets, functions: { date: () => ({ load() {}, value: 1463 }) } }, async sync() { syncs++; } }); } },
    setTimeout(fn, ms) { timers.push({ fn, ms }); }, Date,
  });
  vm.runInContext(scripts.office_adapter, ctx);
  return { byId, writes, loads, timers, ready: () => ready({ host: "Excel" }), activate: id => activated({ worksheetId: id }),
    counts: () => [runCount, syncs] };
}

test("late Office host upgrades preview once, preserves activated tabs and reads actual Excel date formats", async () => {
  const host = officeHost();
  host.timers.find(t => t.ms === 1800).fn(); await new Promise(resolve => setImmediate(resolve));
  assert.match(host.byId("addinModePill").textContent, /Preview/);
  host.ready(); await new Promise(resolve => setImmediate(resolve));
  assert.match(host.byId("addinModePill").textContent, /Live Excel/);
  assert.equal(host.byId("addinSyncBtn").events.get("click").length, 1);
  assert.equal(host.byId("addinChartType").events.get("change").length, 1);
  assert.equal(host.byId("addinChartType").events.has("input"), false);
  assert.ok(host.loads.includes("text") && host.loads.includes("numberFormat"));
  assert.match(host.byId("addinTbody").children[0].innerHTML, /2024-01-01/);
  assert.match(host.byId("addinTbody").children[0].innerHTML, /title="77">77/);
  const before = host.counts();
  await host.activate("{LIVE}");
  assert.deepEqual(host.counts(), before);
  await host.byId("addinLookupBtn").fire();
  assert.ok(host.byId("modalBody").innerHTML.includes("Live &lt;A&gt;"));
  assert.ok(!host.byId("modalBody").innerHTML.includes("Live <A>"));
});

test("each Office cleaning operation submits only changed cells in one Excel.run and one sync", async () => {
  const h = officeHost(); h.ready(); await new Promise(resolve => setImmediate(resolve));
  await h.byId("addinCleanBtn").fire();
  const checkBatch = async button => {
    const before = h.counts();
    await h.byId(button).fire();
    assert.deepEqual(h.counts().map((v, i) => v - before[i]), [1, 1]);
    return h.writes.splice(0);
  };
  h.byId("clFind").value = "Abc"; h.byId("clRep").value = "$&"; h.byId("clMatchCase").checked = true;
  assert.deepEqual(await checkBatch("clRunFR"), [[3, 1, "$&  one"], [4, 1, "$&"]]);
  h.byId("clFillCol").value = "Fill"; h.byId("clFillVal").value = "0";
  assert.deepEqual(await checkBatch("clRunFill"), [[3, 4, 0], [4, 4, 0]]);
  assert.deepEqual(await checkBatch("clTrim"), [[3, 1, "$& one"]]);
});

test("mixed percentage auto input follows the frozen per-cell rule in preview, apply and display", async () => {
  const e = engine([["Group", "Rate"], ["A", .5], ["B", 50], ["C", "0.5%"]]); await e.load();
  const input = { column: "Rate", format: { type: "percentage", percent_scale: "auto" } };
  const preview = await e.sheet("columns/format/preview", input);
  assert.deepEqual(plain(preview.samples.map(s => s.after_display)), ["50.00%", "50.00%", "0.50%"]);
  const applied = await e.sheet("columns/format", input);
  assert.equal(applied.format.percent_scale, "fraction");
  assert.deepEqual(plain((await e.sheet("query")).rows.map(r => r.values.Rate)), [.5, .5, .005]);
});

test("no-op edits and cleaning preserve redo, and invalid cell edits do not dirty a workbook", async () => {
  const e = engine(); await e.load();
  await assert.rejects(e.sheet("rows/1/cell", { column: "missing", value: 2 }));
  assert.equal((await e.api("/api/workbook")).dirty, false);
  await e.sheet("rows/1/cell", { column: "b", value: 3 }); await e.sheet("undo");
  await e.sheet("rows/1/cell", { column: "b", value: 1 });
  await e.sheet("tools/trim");
  await e.sheet("tools/find-replace", { find_text: "missing", replace_text: "x" });
  await e.sheet("tools/remove-duplicates");
  assert.equal((await e.sheet("redo")).redone, true);
  assert.equal((await e.sheet("query")).rows[0].values.b, 3);
});

test("import retains native number masks, calendar values and leading-zero text", async () => {
  const e = engine();
  const grid = [["Amount", "Day", "Rate", "Phone"], [25, new Date("2024-01-01T00:00:00Z"), .25, "0012"]];
  const sheet = { "!ref": "B3:E4", B4: { z: '[$€-407]#,##0.00' }, C4: { z: "dd/mm/yyyy" }, D4: { z: "0.0%" }, E4: { z: "@" } };
  e.window.XLSX = { read: () => ({ SheetNames: ["Data"], Sheets: { Data: sheet } }), utils: {
    decode_range: () => ({ s: { r: 2, c: 1 } }), encode_cell: ({ r, c }) => String.fromCharCode(65 + c) + (r + 1), sheet_to_json: () => grid,
  } };
  const form = new FormData(); form.append("file", new Blob(["data"]), "types.xlsx");
  const res = await e.api("/api/workbook/upload", form);
  const specs = res.sheets[0].column_formats;
  assert.equal(specs.Amount.currency_symbol, "€"); assert.equal(specs.Day.date_format, "DD/MM/YYYY");
  assert.equal(specs.Rate.percent_scale, "fraction"); assert.equal(specs.Phone.type, "text");
  const row = (await e.sheet("query")).rows[0].values;
  assert.equal(row.Day, "2024-01-01"); assert.equal(row.Phone, "0012");
});

test("dashboard comparison and overrides handle empty data, unsupported charts, grouping limits and whole-sheet bounds", () => {
  const empty = makeSheet("Empty", ["A", "B"], []);
  assert.equal(analytics.computeCrossAnalytics({ sheets: new Map() }).workbook_summary.health_score, 0);
  assert.equal(analytics.computeSmartDashboard(empty).charts.length, 4);
  assert.throws(() => analytics.computeSmartDashboard(empty, { chart_specs: [{ type: "unknown" }] }), /Unsupported/);
  const d = analytics.computeSmartDashboard(orders, { slicers: { City: ["Baghdad"] }, chart_specs: [
    { type: "bar", x_col: "Missing" }, { type: "bar", x_col: "City", y_col: "Amount", agg: "avg" },
  ] });
  assert.deepEqual(d.charts[0].items, []);
  assert.equal(d.charts[1].grand_total, 15); assert.equal(d.charts[1].items[0].share_pct, null);
  assert.equal(d.numeric_slicer.max, 1000);
  const c = analytics.computeSmartDashboard(orders, { chart_specs: [{ type: "donut", x_col: "City", y_col: "Amount", agg: "sum", limit: 2 }] }).charts[0];
  assert.equal(c.items.length, 2); assert.equal(c.items[1].label, "أخرى / Other");
  assert.equal(c.items.reduce((sum, i) => sum + i.value, 0), c.grand_total);
});

test("Excel _host_Info URL never falls back to Enterprise demo on slow Office.onReady and opens Fullscreen Studio dialog", async () => {
  const elements = new Map(), timers = [], childMsgs = [], rangeWrites = [];
  let readyCb, dialogMsgCb, openedDialogOpts, openedDialogUrl;
  function el() {
    const events = new Map(), classes = new Set();
    return {
      events, dataset: {}, style: {}, children: [], value: "", textContent: "", checked: false,
      set innerHTML(v) { this.html = v; this.children = []; }, get innerHTML() { return this.html || ""; },
      classList: { add: c => classes.add(c), remove: c => classes.delete(c), contains: c => classes.has(c),
        toggle(c, f) { if (f) classes.add(c); else classes.delete(c); } },
      setAttribute() {}, appendChild(ch) { this.children.push(ch); }, querySelectorAll: () => [],
      querySelector: k => k.startsWith("#") ? byId(k.slice(1)) : el(),
      addEventListener(n, cb) { if (!events.has(n)) events.set(n, []); events.get(n).push(cb); },
      async fire(n = "click") { for (const cb of events.get(n) || []) await cb({ target: this }); },
    };
  }
  function byId(id) { if (!elements.has(id)) elements.set(id, el()); return elements.get(id); }
  const range = {
    isNullObject: false,
    values: [["Product", "Qty"], ["Laptop", 5]],
    numberFormat: [["General", "General"], ["General", "General"]],
    text: [["Product", "Qty"], ["Laptop", "5"]],
    rowIndex: 0, columnIndex: 0, load() {},
  };
  const ws = {
    name: "MyRealSheet", id: "{REAL1}", visibility: "Visible", load() {}, activate() {},
    getUsedRangeOrNullObject: () => range,
    getRangeByIndexes: (r, c, h, w) => ({
      format: { font: {}, fill: {}, autofitColumns() {} },
      clear() {},
      set values(v) { rangeWrites.push({ r, c, h, w, v }); },
    }),
  };
  const worksheets = { items: [ws], load() {}, getItem: () => ws, getActiveWorksheet: () => ws, add: () => ws, onActivated: { add() {} } };
  const window = {
    location: { href: "https://sheet-studio.m0stafa.dev/addin.html?v=1.2.0&_host_Info=Excel$Mac$16.01$en-US", origin: "https://sheet-studio.m0stafa.dev" },
    addEventListener() {},
    SheetFormat: format,
    ExcelCharts: { render() {}, fmtNum: String },
    BrowserAnalytics: analytics,
    BrowserWorkbookEngine: { DEMO_SHEETS: [{ name: "EnterpriseDemo", columns: ["Demo"], rows: [["bad"]] }] },
  };
  const Office = {
    HostType: { Excel: "Excel" },
    PlatformType: { Mac: "Mac", OfficeOnline: "OfficeOnline" },
    AsyncResultStatus: { Succeeded: "succeeded" },
    EventType: { DialogMessageReceived: "dlg_msg", DialogEventReceived: "dlg_ev" },
    context: {
      platform: "Mac",
      ui: {
        displayDialogAsync(url, opts, cb) {
          openedDialogUrl = url;
          openedDialogOpts = opts;
          cb({
            status: "succeeded",
            value: {
              messageChild(m) { childMsgs.push(JSON.parse(m)); },
              addEventHandler(ev, handler) { if (ev === "dlg_msg") dialogMsgCb = handler; },
              close() {},
            },
          });
        },
      },
    },
    onReady(cb) { readyCb = cb; },
  };
  const ctx = vm.createContext({
    window, URL, Date,
    document: { createElement: el, getElementById: byId, querySelectorAll: () => [], documentElement: el(), referrer: "" },
    localStorage: { getItem: () => "ar", setItem() {} },
    Office,
    Excel: {
      ClearApplyTo: { contents: "Contents" },
      async run(cb) {
        return cb({
          workbook: {
            worksheets,
            functions: { date() { throw new Error("ApiNotSupported"); } },
          },
          async sync() {},
        });
      },
    },
    setTimeout(fn, ms) { timers.push({ fn, ms }); },
  });
  vm.runInContext(scripts.office_adapter, ctx);

  // Even after 1800ms timeout, EnterpriseDemo must NEVER be loaded inside Excel URL
  timers.find(t => t.ms === 1800).fn();
  await new Promise(r => setImmediate(r));
  assert.notEqual(byId("addinActiveSheetTitle").textContent, "EnterpriseDemo");

  // Once Office.onReady resolves, real open sheet loads even if workbook.functions.date throws
  readyCb({ host: "Excel" });
  await new Promise(r => setImmediate(r));
  assert.equal(byId("addinActiveSheetTitle").textContent, "MyRealSheet");

  // Clicking Fullscreen opens 92%x90% Office Dialog and syncs two-way
  await byId("addinFullscreenBtn").fire("click");
  assert.match(openedDialogUrl, /index\.html\?excelDialog=1/);
  assert.deepEqual(plain(openedDialogOpts), { height: 90, width: 92, displayInIframe: false });

  await dialogMsgCb({ message: JSON.stringify({ type: "SS_DIALOG_READY" }) });
  assert.equal(childMsgs.at(-1).type, "SS_WORKBOOK_SNAPSHOT");
  assert.equal(childMsgs.at(-1).payload.sheets[0].name, "MyRealSheet");

  await dialogMsgCb({
    message: JSON.stringify({
      type: "SS_APPLY_SNAPSHOT",
      activeSheetName: "MyRealSheet",
      payload: {
        sheets: [{ name: "MyRealSheet", columns: ["Product", "Qty"], rows: [{ _id: 1, values: { Product: "Monitor", Qty: 12 } }] }],
      },
    }),
  });
  await new Promise(r => setImmediate(r));
  assert.equal(rangeWrites.length, 1);
  assert.deepEqual(plain(rangeWrites[0].v), [["Product", "Qty"], ["Monitor", 12]]);
});

test("BrowserWorkbookEngine snapshot import/export and mutation hooks support Fullscreen Excel sync", async () => {
  const e = engine();
  const mutations = [];
  e.window.BrowserWorkbookEngine.onMutation(p => mutations.push(p));
  const wb = e.window.BrowserWorkbookEngine.importWorkbookSnapshot({
    filename: "LiveExcel.xlsx",
    sheets: [{ name: "Sales", columns: ["Item", "Total"], rows: [{ _id: 1, values: { Item: "Phone", Total: 900 } }] }],
  });
  assert.equal(wb.sheets[0].name, "Sales");
  assert.equal(wb.sheets[0].row_count, 1);
  await e.api("/api/sheet/Sales/rows", { values: { Item: "Tablet", Total: 600 } }, "POST");
  assert.equal(mutations.length, 1);
  const snap = e.window.BrowserWorkbookEngine.exportWorkbookSnapshot();
  assert.equal(snap.sheets[0].rows.length, 2);
  assert.equal(snap.sheets[0].rows[1].values.Item, "Tablet");
});
