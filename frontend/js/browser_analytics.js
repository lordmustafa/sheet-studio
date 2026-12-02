// Workbook analytics operates on the same {_id, values} records used by the virtual REST API.
(function (root) {
  "use strict";
  const format = root.SheetFormat || (typeof require === "function" && require("./format_utils.js"));
  const num = format.parseNumber;
  const present = v => v != null && String(v).trim() !== "";
  const norm = v => String(v ?? "").trim().normalize("NFKC").toLowerCase();
  const header = v => norm(v).replace(/[أإآٱ]/g, "ا").replace(/ة/g, "ه").replace(/ى/g, "ي")
    .replace(/[ـً-ٰٟ]/g, "").replace(/[\s_-]+/gu, " ").trim();
  const normalizedKey = v => { const n = num(v); return Number.isInteger(n) ? String(n) : norm(v); };
  const isoDate = /^\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}(?::\d{2})?)?$/;
  const round = (n, digits = 1) => Number(n.toFixed(digits));
  const pct = (n, total) => total ? round(100 * n / total) : 0;
  const sum = a => a.reduce((s, v) => s + v, 0);
  const min = a => a.reduce((m, v) => Math.min(m, v), Infinity);
  const max = a => a.reduce((m, v) => Math.max(m, v), -Infinity);
  const metricTypes = ["number", "currency", "integer", "percentage"];
  const rateName = /%|٪|نسبة|معدل|هامش|percent|rate\b|ratio|margin|discount|pct|خصم/i;
  const emptyLabel = "(فارغ)", otherLabel = "أخرى / Other";
  const groupLabel = v => !present(v) ? emptyLabel : typeof v === "boolean" ? String(v).toUpperCase() : String(v).trim();
  const additiveName = /amount|total|\bnet\b|revenue|sales|turnover|مبلغ|صافي|إجمالي|اجمالي|مبيعات|إيراد|ايراد|المصروفات|رصيد|balance/i;
  const priceName = /price|salary|cost|wage|fee|سعر|راتب|رواتب|تكلفة|كلفة|أجر|رسوم|حوافز/i;
  const keyName = /(?:\bid\b|id$|code|key|number|رقم|رمز|معرف|كود)/i;
  const quantile = (sorted, q) => {
    const pos = (sorted.length - 1) * q, floor = Math.floor(pos);
    return sorted[floor] + (sorted[Math.ceil(pos)] - sorted[floor]) * (pos - floor);
  };
  const numbers = (rows, col) => rows.map(r => num(r.values[col])).filter(v => v !== null);
  function aggregate(values, agg, count) {
    if (agg === "count") return count;
    if (!values.length) return 0;
    if (agg === "min") return min(values);
    if (agg === "max") return max(values);
    if (agg === "median") return quantile(values.slice().sort((a, b) => a - b), .5);
    if (agg === "avg") return sum(values) / values.length;
    return sum(values);
  }

  function day(value, spec = {}) {
    if (!present(value)) return null;
    if (typeof value === "string" && isoDate.test(value.trim())) return value.trim().slice(0, 10);
    const parsed = format.coerceValue(value, { ...spec, type: "date" });
    return parsed.ok && parsed.value ? parsed.value : null;
  }

  const primaryKeywords = ["فعلي", "actual", "صافي", "net", "اجمالي", "total", "مبلغ", "amount", "المبيعات", "sales",
    "revenue", "ايراد", "الراتب", "salary", "قيمه", "value", "بيع", "price", "cost", "تكلفه"];
  function profile(sheet, health = false) {
    const types = Object.create(null), unique = Object.create(null), samples = Object.create(null), totals = new Map(), typeShares = [];
    let filled = 0, numericCount = 0, outlierCount = 0;
    for (const col of sheet.columns) {
      const seen = new Set(), kinds = new Map(), sampleKinds = new Map(), nums = [];
      let count = 0, total = 0, emails = 0;
      sheet.rows.forEach(({ values }, index) => {
        const v = values[col];
        if (!present(v)) return;
        filled++;
        const n = num(v), text = String(v).trim();
        seen.add(text);
        const kind = typeof v === "boolean" ? "boolean" : n != null ? "number" : isoDate.test(text) ? "date" : "text";
        if (index < 400) {
          count++; sampleKinds.set(kind, (sampleKinds.get(kind) || 0) + 1);
          if (kind === "text" && /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(text)) emails++;
        }
        if (health) kinds.set(kind, (kinds.get(kind) || 0) + 1);
        if (n != null) { total += n; if (health) nums.push(n); }
      });
      const inferred = count && ["boolean", "number", "date"].find(k => sampleKinds.get(k) >= .8 * count);
      const type = sheet.column_formats?.[col]?.type || inferred || (count && emails >= .8 * count ? "email" : "text");
      types[col] = type;
      totals.set(col, total);
      unique[col] = seen.size; samples[col] = [...seen].slice(0, 12);
      if (kinds.size) typeShares.push(max([...kinds.values()]) / sum([...kinds.values()]));
      if (health && metricTypes.includes(type) && type !== "percentage" && !rateName.test(col) && nums.length >= 4) {
        numericCount += nums.length;
        outlierCount += outliers(nums, true).length;
      }
    }
    const numericCols = sheet.columns.filter(c => metricTypes.includes(types[c]));
    const priority = c => {
      const index = primaryKeywords.findIndex(word => header(c).includes(word));
      return (keyName.test(c) ? 100 : 0) + (index < 0 ? primaryKeywords.length : index);
    };
    const metrics = numericCols.slice().sort((a, b) => priority(a) - priority(b) || Math.abs(totals.get(b)) - Math.abs(totals.get(a)));
    const primary = metrics.find(c => types[c] !== "percentage" && !rateName.test(c) && !keyName.test(c)) || null;
    const dates = sheet.columns.filter(c => ["date", "datetime"].includes(types[c]));
    const categories = sheet.columns.filter(c => !metrics.includes(c) && !dates.includes(c));
    const categoryRank = c => (keyName.test(c) ? -2 : 0) + (unique[c] < sheet.rows.length && unique[c] > 1 ? 2 : 0);
    categories.sort((a, b) => categoryRank(b) - categoryRank(a));
    return { types, unique, samples, metrics, numericCols, primary, dates, categories, filled, typeShares, numericCount, outlierCount };
  }

  function sheetSummary(sheet) {
    const p = profile(sheet);
    return { name: sheet.name, row_count: sheet.rows.length, col_count: sheet.columns.length, columns: [...sheet.columns],
      column_types: p.types, column_formats: sheet.column_formats || {}, is_dashboard: !!sheet.is_dashboard,
      numeric_columns: sheet.columns.filter(c => metricTypes.includes(p.types[c])), recommended_group_col: p.categories[0] || p.dates[0] || sheet.columns[0] || null,
      recommended_value_col: p.metrics[0] || null, sample_values: p.samples, unique_counts: p.unique,
      sample_row: { ...sheet.rows[0]?.values }, can_undo: !!sheet.undo?.length, can_redo: !!sheet.redo?.length };
  }

  function overview(store) {
    const sheets = [...store.sheets.values()].map(sheetSummary);
    return { loaded: !!sheets.length, filename: store.filename ?? null, source_url: store.source_url ?? null, provider: store.provider ?? null,
      loaded_at: store.loaded_at ?? null, dirty: !!store.dirty, can_push_graph: false, sheet_count: sheets.length,
      total_rows: sum(sheets.map(s => s.row_count)), total_cells: sum(sheets.map(s => s.row_count * s.col_count)), sheets };
  }

  function outliers(values, exclusive = false) {
    if (values.length < 4) return [];
    const sorted = values.slice().sort((a, b) => a - b);
    const quartile = q => quantile(sorted, exclusive ? ((sorted.length + 1) * q - 1) / (sorted.length - 1) : q);
    const q1 = quartile(.25), q3 = quartile(.75), fence = 1.5 * (q3 - q1);
    if (exclusive && !fence) return [];
    return sorted.filter(v => v < q1 - fence || v > q3 + fence);
  }

  function insight(category, severity, title_en, title_ar, detail_en, detail_ar, hint) {
    const item = { category, severity, title_ar, title_en, detail_ar, detail_en };
    if (hint) item.filter_hint = hint;
    return item;
  }

  function keyIndex(sheet, col) {
    const keys = new Map(), counts = new Map();
    let size = 0;
    for (const r of sheet.rows) {
      const raw = r.values[col];
      if (!present(raw)) continue;
      const k = normalizedKey(raw);
      if (!keys.has(k)) keys.set(k, String(raw).trim());
      counts.set(k, (counts.get(k) || 0) + 1);
      if (++size === 50000) break;
    }
    return { sheet: sheet.name, col, keys, counts, size };
  }

  function relationshipsFor(sheets, profiles) {
    const indexes = sheets.flatMap(s => {
      const p = profiles.get(s);
      return s.columns.filter(c => {
        const type = p.types[c];
        if (p.unique[c] < 2 || ["date", "datetime", "boolean"].includes(type)) return false;
        return !metricTypes.includes(type) || (keyName.test(c) && s.rows.every(r => !present(r.values[c]) || Number.isInteger(num(r.values[c]))));
      }).map(c => keyIndex(s, c));
    });
    const pairs = new Map();
    for (const to of indexes.filter(k => k.keys.size >= k.size * .95)) {
      for (const from of indexes) {
        if (from.sheet === to.sheet) continue;
        let orphan_count = 0, matched_keys = 0;
        const orphan_samples = [];
        for (const [k, raw] of from.keys) {
          if (to.keys.has(k)) matched_keys++;
          else {
            orphan_count += from.counts.get(k);
            if (orphan_samples.length < 5) orphan_samples.push(raw);
          }
        }
        const overlap = matched_keys / from.keys.size;
        if (matched_keys < 2 || overlap < .6) continue;
        const a = header(from.col), b = header(to.col);
        const similar = a === b ? 1 : a.includes(b) || b.includes(a) ? .6 :
          a.split(" ").some(t => b.split(" ").includes(t)) ? (keyName.test(a) && keyName.test(b) ? .35 : .25) : 0;
        const confidence = Math.round(overlap * 60 + similar * 25 + 15 * to.keys.size / to.size);
        const pair = JSON.stringify([[from.sheet, from.col], [to.sheet, to.col]].sort((a, b) => a[0].localeCompare(b[0])));
        const prev = pairs.get(pair), overlap_pct = round(100 * overlap);
        if (prev && (prev.overlap_pct > overlap_pct || (prev.overlap_pct === overlap_pct && prev.confidence >= confidence))) continue;
        pairs.set(pair, { from_sheet: from.sheet, from_col: from.col, to_sheet: to.sheet, to_col: to.col, matched_keys,
          from_unique: from.keys.size, to_unique: to.keys.size, overlap_pct, cardinality: from.keys.size === from.size ? "1:1" : "N:1",
          orphan_count, orphan_samples, confidence, fromRows: from.size });
      }
    }
    return [...pairs.values()].sort((a, b) => b.confidence - a.confidence || b.overlap_pct - a.overlap_pct).slice(0, 30);
  }

  function computeCrossAnalytics(store, opts = {}) {
    const sheets = [...store.sheets.values()].filter(s => (opts.include_dashboards || !s.is_dashboard) && (!opts.sheets?.length || opts.sheets.includes(s.name)));
    const shared = new Map(), profiles = new Map(), typeShares = [], sheets_comparison = [], insights = [];
    let cells = 0, duplicates = 0, nrows = 0, ncols = 0, goodHeaders = 0, numericCount = 0, outlierCount = 0;
    for (const s of sheets) {
      const p = profile(s, true), col = p.primary, nums = col ? numbers(s.rows, col) : [];
      profiles.set(s, p);
      const seen = new Set(s.rows.map(r => JSON.stringify(s.columns.map(c => norm(r.values[c])))));
      const duplicate_rows = s.rows.length - seen.size, size = s.rows.length * s.columns.length;
      cells += size; for (const share of p.typeShares) typeShares.push(share); duplicates += duplicate_rows;
      nrows += s.rows.length; ncols += s.columns.length; outlierCount += p.outlierCount; numericCount += p.numericCount;
      for (const c of s.columns) {
        const h = header(c);
        if (h && !/^column \d+$/i.test(h) && !/ \(\d+\)$/.test(c)) goodHeaders++;
        if (!h || /^column \d+$/i.test(h) || shared.get(h)?.some(o => o.sheet === s.name)) continue;
        if (!shared.has(h)) shared.set(h, []);
        shared.get(h).push({ sheet: s.name, column: c });
      }
      const item = { name: s.name, row_count: s.rows.length, col_count: s.columns.length, completeness_pct: size ? pct(p.filled, size) : 100,
        duplicate_rows, numeric_cols: p.numericCols, primary_metric_col: col, date_cols: p.dates,
        category_cols: s.columns.filter(c => p.types[c] === "text" && !keyName.test(c) && p.unique[c] >= 2 && p.unique[c] <= Math.min(30, Math.max(2, Math.floor(s.rows.length * .6))) && p.unique[c] < s.rows.length * .95) };
      for (const agg of ["sum", "avg", "median", "min", "max"]) item["primary_metric_" + agg] = nums.length ? round(aggregate(nums, agg), 4) : null;
      sheets_comparison.push(item);
    }
    const relationships = relationshipsFor(sheets, profiles);
    const populated = sheets_comparison.filter(s => s.row_count);
    const completeness = populated.length ? sum(populated.map(s => s.completeness_pct)) / populated.length : 0;
    const arabic = opts.lang ? opts.lang === "ar" : !store.sheets.size || [...store.sheets.keys()].some(n => /[\u0600-\u06ff]/.test(n));
    const health = [
      ["completeness", "Completeness", "الاكتمال", 30, completeness / 100],
      ["type_consistency", "Type consistency", "اتساق الأنواع", 20, typeShares.length ? sum(typeShares) / typeShares.length : 1],
      ["uniqueness", "Uniqueness", "التفرد", 15, nrows ? 1 - duplicates / nrows : 1],
      ["key_integrity", "Key integrity", "سلامة المفاتيح", 15, relationships.length ? sum(relationships.map(r => 1 - r.orphan_count / r.fromRows)) / relationships.length : 1],
      ["header_quality", "Header quality", "جودة العناوين", 10, ncols ? goodHeaders / ncols : 1],
      ["outlier_stability", "Outlier stability", "استقرار القيم", 10, numericCount ? 1 - outlierCount / numericCount : 1],
    ];
    const health_breakdown = Object.fromEntries(health.map(([key, , , weight, ratio]) => [key, nrows ? round(weight * ratio) : 0]));
    const workbook_summary = { sheet_count: store.sheets.size, analyzed_sheets: sheets.length, total_rows: nrows,
      total_columns: ncols, total_cells: cells, avg_completeness_pct: round(completeness),
      duplicate_rows_total: duplicates, health_score: Math.min(100, Math.round(sum(Object.values(health_breakdown)))), health_breakdown };
    const requests = opts.metric_requests?.length ? opts.metric_requests : sheets_comparison.filter(s => s.primary_metric_col).map(s => ({
      sheet: s.name, column: s.primary_metric_col, agg: rateName.test(s.primary_metric_col) || store.sheets.get(s.name).column_formats?.[s.primary_metric_col]?.type === "percentage" ? "avg" : "sum" }));
    const metric_comparison = [];
    for (const { sheet, column, agg = "sum" } of requests) {
      const s = store.sheets.get(sheet);
      if (!s?.columns.includes(column) || !["count", "count_unique", "sum", "avg", "median", "min", "max"].includes(agg)) continue;
      const values = numbers(s.rows, column), nonempty = s.rows.map(r => r.values[column]).filter(present);
      const result = agg === "count_unique" ? new Set(nonempty.map(normalizedKey)).size :
        agg !== "count" && !values.length ? null : aggregate(values, agg, nonempty.length);
      metric_comparison.push({ label: sheet + " · " + column + " (" + agg.toUpperCase() + ")", sheet, column, agg,
        value: result == null ? null : round(result, 4), row_count: s.rows.length });
    }
    for (const r of relationships.slice(0, 4)) insights.push(insight("relationship", r.orphan_count ? "warning" : "positive",
      r.from_sheet + " → " + r.to_sheet, r.from_sheet + " ← " + r.to_sheet, r.overlap_pct + "% key overlap on " + r.from_col + "; unmatched keys: " + r.orphan_count,
      "تطابق المفاتيح " + r.overlap_pct + "% في " + r.from_col + "، مفاتيح غير مطابقة: " + r.orphan_count));
    if (duplicates) insights.push(insight("duplicates", "warning", "Duplicate rows", "صفوف مكررة", String(duplicates) + " duplicate rows across sheets", duplicates + " صفوف مكررة عبر الأوراق"));
    insights.push(insight("health", "info", "Workbook health", "سلامة المصنف", "Health score: " + workbook_summary.health_score + "/100", "درجة الصحة: " + workbook_summary.health_score + "/100"));
    const charts = { rows_by_sheet: sheets_comparison.map(s => ({ label: s.name, value: s.row_count })),
      completeness_by_sheet: sheets_comparison.map(s => ({ label: s.name, value: s.completeness_pct })),
      primary_totals_by_sheet: sheets_comparison.filter(s => s.primary_metric_col).map(s => ({ label: s.name + " (" + s.primary_metric_col + ")", value: s.primary_metric_sum, sheet: s.name, column: s.primary_metric_col })),
      health_radar: health.map(([key, label_en, label_ar, weight]) => ({ label_ar, label_en, label: arabic ? label_ar : label_en, value: round(100 * health_breakdown[key] / weight) })) };
    return { workbook_summary, sheets_comparison, relationships: relationships.map(({ fromRows, ...publicFields }) => publicFields), shared_columns: [...shared].filter(([, v]) => new Set(v.map(x => x.sheet)).size > 1)
      .map(([, occurrences]) => ({ normalized: occurrences[0].column, occurrences })).sort((a, b) => b.occurrences.length - a.occurrences.length), metric_comparison, charts, insights };
  }

  function matches(value, filter) {
    const s = norm(value), target = norm(filter.value);
    const a = num(value), b = num(filter.value), both = a != null && b != null;
    const x = both ? a : s, y = both ? b : target;
    switch (filter.op) {
      case "empty": return !s;
      case "not_empty": return !!s;
      case "not_contains": return !s.includes(target);
      case "starts_with": return s.startsWith(target);
      case "ends_with": return s.endsWith(target);
      case "equals": return x === y;
      case "not_equals": return x !== y;
      case "gt": return x > y;
      case "gte": return x >= y;
      case "lt": return x < y;
      case "lte": return x <= y;
      case "between": {
        const z = both ? num(filter.value2) : norm(filter.value2);
        return z != null && ((x >= y && x <= z) || (x >= z && x <= y));
      }
      case "in_list": {
        const items = target.split(/[,،|]/).map(norm).filter(Boolean);
        return !items.length || items.includes(s);
      }
      default: return s.includes(target);
    }
  }

  function selectRows(sheet, opts, omit) {
    const search = norm(opts.search), filters = (opts.filters || []).filter(f => sheet.columns.includes(f.column));
    const selections = Object.entries(opts.slicers || {}).filter(([c, vals]) => c !== omit && sheet.columns.includes(c) && vals?.length)
      .map(([c, vals]) => [c, new Set([].concat(vals).map(groupLabel))]);
    const d = opts.date_range, n = opts.numeric_range;
    return sheet.rows.filter(({ values }) => {
      if (search && !sheet.columns.some(c => norm(values[c]).includes(search))) return false;
      const satisfies = f => matches(values[f.column], f);
      if (filters.length && !(opts.filter_logic === "or" ? filters.some(satisfies) : filters.every(satisfies))) return false;
      if (selections.some(([c, vals]) => !vals.has(groupLabel(values[c])))) return false;
      if (sheet.columns.includes(d?.column) && (d.from || d.to)) {
        const v = day(values[d.column], sheet.column_formats?.[d.column]);
        if (!v || (d.from && v < d.from) || (d.to && v > d.to)) return false;
      }
      if (sheet.columns.includes(n?.column) && (present(n.min) || present(n.max))) {
        const v = num(values[n.column]);
        if (v == null || (present(n.min) && v < n.min) || (present(n.max) && v > n.max)) return false;
      }
      return true;
    });
  }

  function buckets(rows, col, labelFor = groupLabel) {
    const groups = new Map();
    for (const r of rows) {
      const label = labelFor(r.values[col]);
      if (label == null) continue;
      if (!groups.has(label)) groups.set(label, []);
      groups.get(label).push(r);
    }
    return groups;
  }

  function histogram(values) {
    if (!values.length) return [];
    const lo = min(values), hi = max(values);
    const count = hi === lo ? 1 : Math.min(new Set(values).size, Math.max(5, Math.min(20, Math.ceil(Math.log2(values.length) + 1))));
    const width = (hi - lo) / count;
    const bins = Array.from({ length: count }, (_, i) => {
      const low = lo + width * i, high = i + 1 === count ? hi : lo + width * (i + 1);
      return { label: String(+low.toPrecision(5)) + " – " + String(+high.toPrecision(5)), min: low, max: high, count: 0, share_pct: 0 };
    });
    for (const n of values) bins[width ? Math.min(count - 1, Math.floor((n - lo) / width)) : 0].count++;
    bins.forEach(b => { b.share_pct = pct(b.count, values.length); });
    return bins;
  }

  function buildChart(sheet, rows, p, spec, index) {
    const type = spec.type || "bar", grouped = ["grouped_bar", "stacked_bar"].includes(type);
    if (!["bar", "hbar", "line", "area", "pie", "donut", "scatter", "histogram", "funnel", "radar", "grouped_bar", "stacked_bar"].includes(type)) throw new Error("Unsupported chart type: " + type);
    const x = spec.x_col || "", y = spec.y_col || "", series_col = spec.series_col || "";
    const agg = y ? spec.agg || "sum" : "count", limit = Math.min(50, Math.max(1, Math.trunc(spec.limit || 12)));
    const chart = { id: spec.id || "c" + (index + 1), type, x_col: x, y_col: y, series_col, agg, limit,
      title_ar: spec.title || ((y || "عدد السجلات") + " حسب " + x), title_en: spec.title || ((y || "Record count") + " by " + x),
      grand_total: null, items: [], labels: [], series: [], points: [], bins: [], x_label: x, y_label: y };
    const fail = message => ({ ...chart, error: message });
    if (type === "histogram") {
      const col = y || x;
      if (!sheet.columns.includes(col)) return fail("Column not found: " + col);
      chart.x_col = chart.y_col = chart.x_label = col;
      chart.agg = chart.y_label = "count";
      chart.title_en = spec.title || "Distribution of " + col;
      chart.title_ar = spec.title || "توزيع " + col;
      chart.bins = histogram(numbers(rows, col));
      chart.items = chart.bins.map(b => ({ ...b, value: b.count }));
      chart.grand_total = sum(chart.bins.map(b => b.count));
      return chart;
    }
    if (!sheet.columns.includes(x) || (y && !sheet.columns.includes(y))) return fail("Unknown chart column");
    if (type === "scatter") {
      if (!y) return fail("Scatter requires a numeric Y column");
      chart.title_en = spec.title || y + " vs " + x;
      chart.title_ar = spec.title || y + " مقابل " + x;
      const labelCol = sheet.columns.find(c => c !== x && c !== y && !metricTypes.includes(p.types[c]) && !p.dates.includes(c));
      for (const r of rows) {
        const nx = num(r.values[x]), ny = num(r.values[y]);
        if (nx != null && ny != null) chart.points.push({ x: round(nx, 4), y: round(ny, 4), label: groupLabel(labelCol ? r.values[labelCol] : r._id), row_id: r._id });
        if (chart.points.length === 500) break;
      }
      chart.grand_total = chart.points.length;
      return chart;
    }
    const trend = ["line", "area"].includes(type), dateTrend = trend && p.dates.includes(x);
    let labelFor = groupLabel;
    if (dateTrend) {
      const dates = rows.map(r => day(r.values[x], sheet.column_formats?.[x])).filter(Boolean).sort();
      chart.grain = dates.length && Date.parse(dates.at(-1)) - Date.parse(dates[0]) <= 62 * 86400000 ? "day" : "month";
      labelFor = v => day(v, sheet.column_formats?.[x])?.slice(0, chart.grain === "day" ? 10 : 7);
    }
    const groups = buckets(rows, x, labelFor);
    const calc = group => agg === "count_unique" ? new Set(group.map(r => r.values[y]).filter(present).map(groupLabel)).size :
      aggregate(numbers(group, y), agg, group.length);
    const items = [...groups].map(([label, group]) => ({ label, value: round(calc(group), 4), count: group.length }));
    const all = dateTrend ? [...groups.values()].flat() : rows;
    chart.grand_total = round(calc(all), 4);
    const additive = ["sum", "count", "count_unique"].includes(agg), total = sum(items.map(i => i.value));
    for (const item of items) item.share_pct = total && additive ? pct(item.value, total) : null;
    if (trend) items.sort((a, b) => a.label.localeCompare(b.label, undefined, { numeric: true }));
    else items.sort((a, b) => b.value - a.value || a.label.localeCompare(b.label));
    chart.items = dateTrend ? items.slice(-366) : items.slice(0, limit);
    if (["pie", "donut"].includes(type) && ["sum", "count"].includes(agg) && items.length > limit) {
      const keep = Math.max(1, limit - 1), tail = items.slice(keep), value = sum(tail.map(i => i.value));
      chart.items = [...items.slice(0, keep), { label: otherLabel, value, count: sum(tail.map(i => i.count)), share_pct: total ? pct(value, total) : null }];
    }
    chart.labels = chart.items.map(i => i.label);
    if (grouped) {
      if (!series_col || !sheet.columns.includes(series_col)) {
        chart.series = [{ name: y || "Count", values: chart.items.map(i => i.value) }];
        if (series_col) chart.error = "Unknown series column: " + series_col;
      } else {
        const ranked = [...buckets(rows, series_col)].sort((a, b) => calc(b[1]) - calc(a[1]) || a[0].localeCompare(b[0]));
        const names = ranked.slice(0, 8).map(([name]) => name), allowed = new Set(names);
        if (ranked.length > 8) names.push(otherLabel);
        const matrix = new Map(chart.labels.map(label => [label, buckets(groups.get(label), series_col, v => allowed.has(groupLabel(v)) ? groupLabel(v) : otherLabel)]));
        chart.series = names.map(name => ({ name, values: chart.labels.map(label => round(calc(matrix.get(label).get(name) || []), 4)) }));
      }
    }
    return chart;
  }

  function correlation(rows, a, b) {
    let count = 0, mx = 0, my = 0, xx = 0, yy = 0, xy = 0;
    for (const r of rows) {
      const x = num(r.values[a]), y = num(r.values[b]);
      if (x == null || y == null) continue;
      count++;
      const dx = x - mx, dy = y - my;
      mx += dx / count; my += dy / count;
      xx += dx * (x - mx); yy += dy * (y - my); xy += dx * (y - my);
    }
    return count >= 3 && xx && yy ? xy / Math.sqrt(xx * yy) : 0;
  }

  function smartInsights(sheet, rows, p, primary) {
    const insights = [];
    if (!rows.length) return insights;
    const useMetric = primary && p.types[primary] !== "percentage" && !rateName.test(primary);
    const metricEn = useMetric ? primary : "records", metricAr = useMetric ? primary : "السجلات";
    for (const category of p.categories.slice(0, 2)) {
      const chart = buildChart(sheet, rows, p, { x_col: category, y_col: useMetric ? primary : "", agg: useMetric ? "sum" : "count", limit: 50 }, 0);
      const items = chart.items.filter(i => i.label !== emptyLabel), top = items[0];
      if (items.length < 2 || chart.grand_total <= 0) continue;
      if (top.share_pct >= 40) {
        insights.push(insight("concentration", "positive", "High concentration in " + top.label, "تركّز مرتفع في " + top.label,
          top.label + " accounts for " + top.share_pct + "% of total " + metricEn, "تستحوذ " + top.label + " على " + top.share_pct + "% من إجمالي " + metricAr,
          { column: category, value: top.label }));
        break;
      }
      const count = Math.ceil(items.length / 5), share = pct(sum(items.slice(0, count).map(i => i.value)), chart.grand_total);
      if (items.length >= 5 && share >= 80) {
        insights.push(insight("pareto", "info", "Pareto pattern in " + category, "قاعدة باريتو في " + category,
          count + " of " + items.length + " categories account for " + share + "% of " + metricEn, count + " من " + items.length + " فئات تمثل " + share + "% من " + metricAr,
          { column: category, value: top.label }));
        break;
      }
    }
    const primaryVals = primary ? numbers(rows, primary) : [];
    const unusual = primaryVals.length >= 8 ? outliers(primaryVals) : [];
    if (unusual.length) {
      const examples = unusual.slice().sort((a, b) => Math.abs(b) - Math.abs(a)).slice(0, 3);
      insights.push(insight("outliers", "warning", "Outliers in " + primary, "قيم شاذة في " + primary,
        unusual.length + " values outside the IQR fences, including " + examples.join(", "), unusual.length + " قيم خارج حدود المدى الربيعي، منها " + examples.join("، ")));
    }
    const missing = sheet.columns.map(col => ({ col, count: rows.filter(r => !present(r.values[col])).length }))
      .filter(m => m.count > rows.length * .1).sort((a, b) => b.count - a.count);
    for (const { col, count } of missing.slice(0, 2)) insights.push(insight("missing", "warning", "Missing values in " + col, "قيم مفقودة في " + col,
      count + " empty cells (" + pct(count, rows.length) + "%)", count + " خلايا فارغة (" + pct(count, rows.length) + "%)"));
    let strongest = null;
    const candidates = p.metrics.slice(0, 8);
    if (rows.length >= 8) for (let i = 0; i < candidates.length; i++) for (const b of candidates.slice(i + 1)) {
      const a = candidates[i], paired = rows.filter(r => num(r.values[a]) != null && num(r.values[b]) != null);
      if (paired.length < 8) continue;
      const r = correlation(paired, a, b);
      if (Math.abs(r) >= .6 && (!strongest || Math.abs(r) > Math.abs(strongest.r))) strongest = { a, b, r, count: paired.length };
    }
    if (strongest) {
      const { a, b, r, count } = strongest;
      insights.push(insight("correlation", "info", "Correlation between " + a + " and " + b, "ارتباط بين " + a + " و" + b,
        "Pearson r = " + r.toFixed(2) + " across " + count + " records", "معامل ارتباط بيرسون " + r.toFixed(2) + " عبر " + count + " سجل"));
    }
    if (p.dates.length) {
      const totals = new Map();
      for (const r of rows) {
        const month = day(r.values[p.dates[0]], sheet.column_formats?.[p.dates[0]])?.slice(0, 7);
        const value = useMetric ? num(r.values[primary]) : 1;
        if (month && value != null) totals.set(month, (totals.get(month) || 0) + value);
      }
      const months = [...totals.keys()].sort();
      const [before, after] = months.slice(-2);
      if (after && totals.get(before)) {
        const change = round((totals.get(after) - totals.get(before)) / Math.abs(totals.get(before)) * 100);
        insights.push(insight("trend", change > 5 ? "positive" : change < -5 ? "warning" : "info",
          metricEn + " in " + after, metricAr + " في " + after, change + "% change from " + before, "تغير بنسبة " + change + "% مقارنة بـ " + before));
      }
    }
    return insights.slice(0, 8).map(i => ({ filter_hint: null, ...i }));
  }

  function rankSmartColumns(sheet, p) {
    const ranks = new Map();
    for (const col of p.metrics) {
      const vals = numbers(sheet.rows, col), total = sum(vals);
      if ((keyName.test(col) || /phone|postal|mobile|year|هاتف|جوال|سنة/i.test(col)) && !additiveName.test(col) && !priceName.test(col)) continue;
      if (vals.length >= 5 && vals.every((v, i) => Number.isInteger(v) && (!i || v > vals[i - 1]))) continue;
      const rate = p.types[col] === "percentage" || rateName.test(col);
      const tier = rate ? 3 : additiveName.test(col) ? 0 : priceName.test(col) || p.types[col] === "currency" ? 1 : 2;
      const mean = vals.length ? total / vals.length : 0;
      const cv = mean ? Math.sqrt(sum(vals.map(n => (n - mean) ** 2)) / vals.length) / Math.abs(mean) : 0;
      ranks.set(col, [tier, tier === 2 ? cv : Math.abs(total)]);
    }
    p.metrics = p.numericCols.filter(c => ranks.has(c)).sort((a, b) => ranks.get(a)[0] - ranks.get(b)[0] || ranks.get(b)[1] - ranks.get(a)[1]);
    const categories = sheet.columns.filter(c => !metricTypes.includes(p.types[c]) && !["date", "datetime", "email"].includes(p.types[c]));
    const score = new Map();
    for (const col of categories) {
      const vals = sheet.rows.map(r => r.values[col]).filter(present), count = p.unique[col];
      if (count < 2 || count > 25 || (count > 10 && count / vals.length > .9)) continue;
      const sample = vals.slice(0, 200);
      const code = keyName.test(col) || sample.filter(v => /^[a-z]{1,6}[-_]?\d+$/i.test(v)).length >= .8 * sample.length;
      score.set(col, (code ? 10 : 0) + Math.abs(count - 6));
    }
    p.categories = categories.filter(c => score.has(c)).sort((a, b) => score.get(a) - score.get(b));
  }

  function computeSmartDashboard(sheet, opts = {}) {
    const p = profile(sheet), rows = selectRows(sheet, opts), ratio = pct(rows.length, sheet.rows.length);
    const rate = c => p.types[c] === "percentage" || rateName.test(c);
    const textCols = p.categories;
    rankSmartColumns(sheet, p);
    const primary = p.metrics[0] || "", category = p.categories[0] || textCols[0] || p.dates[0] || sheet.columns[0];
    const agg = primary ? rate(primary) ? "avg" : "sum" : "count";
    const kpis = [{ id: "kpi_rows", label_ar: "السجلات المفلترة", label_en: "Filtered Rows", value: rows.length, formatted: rows.length.toLocaleString("en-US"),
      sub_ar: "من أصل " + sheet.rows.length + " سجل (" + ratio + "%)", sub_en: "of " + sheet.rows.length + " total rows (" + ratio + "%)", column: null, agg: "count", tone: "emerald" }];
    const chosen = p.metrics.slice(0, 3), firstRate = p.metrics.find(rate);
    if (firstRate && !chosen.some(rate)) chosen.push(firstRate);
    const tones = ["emerald", "blue", "violet", "amber", "rose", "cyan"];
    function addKpi(col, operation, value, sub_ar, sub_en) {
      const labels = { avg: ["متوسط ", "Average "], sum: ["إجمالي ", "Total "], count_unique: ["عدد القيم الفريدة في ", "Unique "] };
      const spec = sheet.column_formats?.[col];
      const formatted = value == null ? "—" : spec && operation !== "count_unique" ? format.formatCellValue(value, spec, opts.lang) :
        value.toLocaleString("en-US", { maximumFractionDigits: 2 }) + (operation === "avg" && /[%٪]/.test(col) ? "%" : "");
      kpis.push({ id: "kpi_" + operation + "_" + col, label_ar: labels[operation][0] + col, label_en: labels[operation][1] + col,
        value, formatted, sub_ar, sub_en, column: col, agg: operation, tone: tones[kpis.length] });
    }
    for (const col of chosen) {
      const operation = rate(col) || (/price|سعر/i.test(col) && !additiveName.test(col)) ? "avg" : "sum", values = numbers(rows, col);
      const value = values.length ? round(aggregate(values, operation), 4) : null;
      addKpi(col, operation, value, values.length + " قيم رقمية", values.length + " numeric values");
    }
    if (primary && !kpis.some(k => k.column === primary && k.agg === "avg") && rows.length && kpis.length < 6) {
      const vals = numbers(rows, primary);
      if (vals.length) {
        const median = round(aggregate(vals, "median"), 4);
        addKpi(primary, "avg", round(aggregate(vals, "avg"), 4), "الوسيط " + median, "Median " + median);
      }
    }
    if (p.categories.length && kpis.length < 6) {
      const groups = buckets(rows.filter(r => present(r.values[category])), category), top = [...groups].sort((a, b) => b[1].length - a[1].length)[0]?.[0] || "—";
      addKpi(category, "count_unique", groups.size, "الأكثر: " + top, "Top: " + top);
    }
    const slicerCols = Object.keys(opts.slicers || {}).filter(c => sheet.columns.includes(c));
    for (const c of p.categories) if (!slicerCols.includes(c) && slicerCols.length < 4) slicerCols.push(c);
    const slicer_defs = slicerCols.map(col => {
      const groups = buckets(selectRows(sheet, opts, col), col), selected = new Set([].concat(opts.slicers?.[col] || []).map(groupLabel));
      for (const value of selected) if (!groups.has(value)) groups.set(value, []);
      const options = [...groups].map(([value, group]) => ({ value, count: group.length, selected: selected.has(value) }))
        .sort((a, b) => b.count - a.count || a.value.localeCompare(b.value)).filter((opt, i) => i < 30 || opt.selected);
      return { column: col, type: "category", options };
    });
    const dateCol = sheet.columns.includes(opts.date_range?.column) ? opts.date_range.column : p.dates[0];
    const numCol = sheet.columns.includes(opts.numeric_range?.column) ? opts.numeric_range.column : primary || p.numericCols[0];
    const dates = dateCol ? sheet.rows.map(r => day(r.values[dateCol], sheet.column_formats?.[dateCol])).filter(Boolean).sort() : [];
    const nums = numCol ? numbers(sheet.rows, numCol) : [];
    const date_slicer = dateCol ? { column: dateCol, min: dates[0] ?? null, max: dates[dates.length - 1] ?? null } : null;
    const numeric_slicer = numCol ? { column: numCol, min: nums.length ? min(nums) : null, max: nums.length ? max(nums) : null } : null;
    let specs = opts.chart_specs;
    if (!specs?.length) {
      const shareY = primary && !rate(primary) ? primary : "";
      const make = (type, x_col, y_col = primary, op = agg, series_col = "") => ({ type, x_col, y_col, agg: y_col ? op : "count", series_col });
      const second = p.metrics[1], otherCategory = p.categories[1] || category;
      const long = p.samples[category]?.length && sum(p.samples[category].map(v => v.length)) / p.samples[category].length > 14;
      const breakdown = !p.categories.length && primary ? make("histogram", primary) : make(p.unique[category] > 8 || long ? "hbar" : "bar", category);
      const trend = p.dates.length ? make("area", p.dates[0]) : !p.categories[1] && second ? make("scatter", second) : make("donut", otherCategory, shareY);
      const shareCol = p.categories.slice(1).find(c => trend.type !== "donut" || c !== trend.x_col) || category;
      const share = make(p.unique[shareCol] <= 5 || trend.type === "donut" ? "pie" : "donut", shareCol, shareY);
      const rankedPairs = rows.length < 8 ? [] : p.metrics.slice(1).map(col => ({ col, strength: Math.abs(correlation(rows, col, primary)) }))
        .filter(pair => pair.strength >= .6).sort((a, b) => b.strength - a.strength);
      const correlated = rankedPairs[0]?.col;
      const distribution = correlated && trend.type !== "scatter" ? make("scatter", correlated) :
        primary && breakdown.type !== "histogram" ? make("histogram", primary) :
          p.categories[1] ? make("stacked_bar", category, primary, agg, otherCategory) : make("funnel", category, "");
      if (breakdown.type === "histogram" && distribution.type === "funnel" && trend.type === "donut" && !p.categories.length) distribution.type = "bar";
      if (trend.type === "area") trend.limit = 50;
      if (trend.type === "donut") trend.limit = 8;
      share.limit = 8;
      specs = [breakdown, trend, share, distribution].map((spec, i) => ({ ...spec, id: "auto_" + (i + 1) }));
    }
    return { sheet: sheet.name, total_rows: sheet.rows.length, filtered_rows: rows.length, filter_ratio_pct: ratio, kpis, slicer_defs, date_slicer, numeric_slicer,
      charts: specs.map((s, i) => buildChart(sheet, rows, p, s, i)), insights: smartInsights(sheet, rows, p, primary) };
  }

  function safeName(name) {
    return String(name ?? "").replace(/[\[\]:*?/\\\x00-\x1f]/g, "_").trim().replace(/^'+|'+$/g, "").slice(0, 31).replace(/'+$/, "");
  }
  function uniqueName(base, names) {
    const used = new Set([...names].map(norm)), clean = safeName(base) || "Sheet";
    let name = clean;
    for (let i = 2; used.has(norm(name)); i++) {
      const suffix = "_" + i;
      name = clean.slice(0, 31 - suffix.length) + suffix;
    }
    return name;
  }

  function saveDashboardAsSheet(store, payload = {}) {
    if (!store.sheets.size) throw new Error("No workbook loaded");
    if (payload.scope && !["sheet", "cross_sheet"].includes(payload.scope)) throw new Error("Invalid dashboard scope");
    const cross = payload.scope === "cross_sheet", ar = payload.lang !== "en";
    const sheet = store.sheets.get(payload.sheet_name);
    if (!cross && !sheet) throw new Error("Sheet not found");
    const data = cross ? computeCrossAnalytics(store, payload) : computeSmartDashboard(sheet, payload);
    const columns = ar ? ["القسم", "العنصر / المقياس", "التصنيف / التفاصيل", "القيمة", "النسبة / ملاحظات"]
      : ["Section", "Widget / Metric", "Category / Detail", "Value", "Share / Notes"];
    const base = safeName(payload.dashboard_sheet_name || payload.title || ((ar ? "لوحة_" : "Dashboard_") + (sheet?.name || "Workbook"))) || "Dashboard";
    const existing = [...store.sheets.values()].find(s => norm(s.name) === norm(base));
    const name = payload.replace_existing && existing?.is_dashboard ? existing.name : uniqueName(base, store.sheets.keys());
    const rows = [], lang = ar ? "ar" : "en";
    const add = (section, widget, category, value, notes = "") => {
      const cells = [section, widget, category, value, notes];
      rows.push({ _id: rows.length + 1, values: Object.fromEntries(columns.map((c, i) => [c, cells[i] ?? ""])) });
    };
    const kpi = ar ? "مؤشرات" : "KPI", chart = ar ? "الرسم البياني" : "Chart";
    const title = payload.title || (cross ? (ar ? "لوحة تحليل المصنف" : "Workbook Analytics Dashboard") : (ar ? "لوحة معلومات " + sheet.name : sheet.name + " Dashboard"));
    const info = ar ? "معلومات" : "Information";
    add(info, ar ? "العنوان" : "Title", title, "");
    add(info, ar ? "المصدر" : "Source", cross ? (ar ? "المصنف" : "Workbook") : sheet.name, "");
    let widgets_count;
    if (cross) {
      const s = data.workbook_summary;
      for (const [label, value] of Object.entries(s)) if (typeof value === "number") add(kpi, payload.title || name, label, value);
      for (const [key, items] of Object.entries(data.charts)) for (const i of items) add(chart, key, i["label_" + lang] || i.label, i.value);
      for (const r of data.relationships) add(ar ? "العلاقات" : "Relationships", r.from_sheet + " → " + r.to_sheet, r.from_col + " → " + r.to_col, r.overlap_pct, r.cardinality);
      for (const m of data.metric_comparison) add(kpi, m.label, m.sheet, m.value);
      widgets_count = 1 + Object.values(data.charts).filter(group => group.length).length + Number(!!data.relationships.length) + Number(!!data.metric_comparison.length);
    } else {
      add(info, ar ? "السجلات المفلترة" : "Filtered rows", "", data.filtered_rows, data.filter_ratio_pct + "% / " + data.total_rows);
      for (const k of data.kpis) add(kpi, k["label_" + lang], k.column, k.value, k["sub_" + lang]);
      for (const c of data.charts) {
        const title = c["title_" + lang];
        if (c.series.length) for (const ser of c.series) c.labels.forEach((l, i) => add(chart, title, l, ser.values[i], ser.name));
        else if (c.type === "scatter") for (const p of c.points) add(chart, title, p.x, p.y, p.label);
        else for (const it of c.items) add(chart, title, it.label, it.value, it.share_pct == null ? "" : it.share_pct + "%");
      }
      widgets_count = 1 + data.charts.length;
    }
    for (const i of data.insights) add(ar ? "رؤى" : "Insights", i["title_" + lang], i.category, "", i["detail_" + lang]);
    const previous = store.sheets.get(name);
    const undo = previous ? [...previous.undo, JSON.stringify({ columns: previous.columns, rows: previous.rows, column_formats: previous.column_formats,
      nextId: previous.nextId, dashboard_payload: previous.dashboard_payload })].slice(-25) : [];
    const dashboard_payload = { scope: cross ? "cross_sheet" : "sheet", lang, title, source_sheet: cross ? null : sheet.name,
      generated_at: new Date().toISOString().slice(0, 16).replace("T", " "), request: JSON.parse(JSON.stringify(payload)), snapshot: data };
    store.sheets.set(name, { name, columns, rows, nextId: rows.length + 1, undo, redo: [], column_formats: {}, is_dashboard: true, dashboard_payload });
    store.dirty = true;
    return { dashboard_sheet_name: name, row_count: rows.length, widgets_count, workbook: overview(store) };
  }

  root.BrowserAnalytics = { computeCrossAnalytics, computeSmartDashboard, saveDashboardAsSheet, sheetSummary, overview, safeName, uniqueName, matches };
  if (typeof module !== "undefined" && module.exports) module.exports = root.BrowserAnalytics;
})(typeof window !== "undefined" ? window : globalThis);
