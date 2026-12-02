// Shared by the static workbook engine, the dashboard UI and Node.
(function (root) {
  "use strict";
  const TYPES = ["text", "number", "integer", "currency", "percentage", "date", "datetime", "boolean"];
  const CURRENCY_PRESETS = [
    ["$", "دولار ($)", "USD ($)"], ["د.ع", "دينار عراقي (د.ع)", "IQD (د.ع)"],
    ["ر.س", "ريال سعودي (ر.س)", "SAR (ر.س)"], ["€", "يورو (€)", "EUR (€)"],
    ["د.إ", "درهم إماراتي (د.إ)", "AED (د.إ)"], ["£", "جنيه إسترليني (£)", "GBP (£)"],
  ].map(([symbol, label_ar, label_en]) => ({ symbol, label_ar, label_en }));
  const defaults = { type: "text", decimals: 2, thousands: true, currency_symbol: "$", currency_position: "prefix",
    negative_style: "minus", percent_scale: "auto", date_format: "YYYY-MM-DD", bool_style: "yes_no", custom_prefix: "", custom_suffix: "" };

  function normalize(spec = {}) {
    if (!spec || typeof spec !== "object" || Array.isArray(spec)) throw new Error("Format spec must be an object");
    const format = Object.fromEntries(Object.entries(defaults).map(([key, value]) => [key, spec[key] ?? value]));
    format.type = String(format.type).trim().toLowerCase();
    if (!TYPES.includes(format.type)) throw new Error("Unknown column format");
    if (!Number.isFinite(Number(format.decimals))) throw new Error("Invalid decimal precision");
    format.decimals = format.type === "integer" ? 0 : Math.min(10, Math.max(0, Math.trunc(format.decimals)));
    format.currency_symbol = String(format.currency_symbol).slice(0, 12);
    format.thousands = Boolean(format.thousands);
    for (const key of ["custom_prefix", "custom_suffix"]) format[key] = String(format[key]).slice(0, 20);
    for (const [key, choices] of Object.entries({ negative_style: ["minus", "parens"], percent_scale: ["auto", "whole", "fraction"],
      currency_position: ["prefix", "suffix"], bool_style: ["yes_no", "true_false", "check"], date_format: ["YYYY-MM-DD", "MM/DD/YYYY", "DD/MM/YYYY", "YYYY/MM/DD"] })) {
      if (!choices.includes(format[key])) format[key] = defaults[key];
    }
    return format;
  }

  const digits = s => String(s).replace(/[٠-٩]/g, d => d.charCodeAt(0) - 1632).replace(/[۰-۹]/g, d => d.charCodeAt(0) - 1776);
  const empty = v => v == null || (typeof v === "string" && !v.trim());

  function parseNumber(raw) {
    if (typeof raw === "number") return Number.isFinite(raw) ? raw : null;
    if (typeof raw !== "string") return null;
    let s = digits(raw.trim()).replace(/[\u061c\u200e\u200f]/g, "").replace(/٫/g, ".").replace(/−/g, "-");
    const parens = /^\(.*\)$/.test(s);
    if (parens) s = s.slice(1, -1).trim();
    s = s.replace(/[%٪]$/, "").trim();
    if (/^(?:USD|IQD|SAR|EUR|AED|GBP)\s*-/i.test(s)) return null;
    const currency = /^(?:US\$|[$€£¥]|د\.ع|ر\.س|د\.إ|USD|IQD|SAR|EUR|AED|GBP)\s*|\s*(?:US\$|[$€£¥]|د\.ع|ر\.س|د\.إ|USD|IQD|SAR|EUR|AED|GBP)$/gi;
    const sign = /^[+-]/.test(s) ? s[0] : "";
    s = s.slice(sign.length).trim().replace(currency, "");
    if (sign && /^[+-]/.test(s)) return null;
    s = sign + s;
    if (/^[+-]?0\d/.test(s) || (parens && /^[+-]/.test(s))) return null;
    if (/[٬,\u00a0\u202f ]/.test(s)) {
      if (!/^[+-]?\d{1,3}([٬,\u00a0\u202f ])\d{3}(?:\1\d{3})*(?:\.\d+)?$/.test(s)) return null;
      s = s.replace(/[٬,\u00a0\u202f ]/g, "");
    }
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(s)) return null;
    const n = Number(s) * (parens ? -1 : 1);
    return Number.isFinite(n) ? n : null;
  }

  function dateValue(raw, format) {
    if (typeof raw === "number") {
      if (raw < 20000 || raw > 80000 || !Number.isFinite(raw)) return null;
      raw = new Date(Date.UTC(1899, 11, 30) + Math.round(raw * 86400000));
    }
    if (raw instanceof Date) raw = Number.isFinite(raw.getTime()) ? raw.toISOString() : "";
    const s = digits(raw).trim();
    let year, month, day, time;
    const iso = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T ](\d{1,2}:\d{2}(?::\d{2})?)(?:\.\d+)?Z?)?$/.exec(s);
    if (iso) [, year, month, day, time] = iso;
    else {
      const local = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})(?:[T ](\d{1,2}:\d{2}(?::\d{2})?))?$/.exec(s);
      if (!local) {
        if (!/^(?:\d{1,2} [a-z]+ \d{4}|[a-z]+ \d{1,2},? \d{4})$/i.test(s)) return null;
        const ms = Date.parse(s + " UTC");
        return Number.isFinite(ms) ? dateValue(new Date(ms), format) : null;
      }
      [, day, month, year, time] = local;
      if (Number(month) > 12 || (Number(day) <= 12 && format.date_format === "MM/DD/YYYY")) [month, day] = [day, month];
    }
    const date = [year, month.padStart(2, "0"), day.padStart(2, "0")].join("-");
    if (time) time = time.replace(/^([0-9]):/, "0$1:");
    const dt = new Date(date + "T" + (time || "00:00") + "Z");
    if (!Number.isFinite(dt.getTime()) || dt.toISOString().slice(0, 10) !== date) return null;
    return format.type === "datetime" ? date + " " + (time || "00:00").slice(0, 5) : date;
  }

  function coerceValue(raw, spec = {}) {
    const f = normalize(spec);
    let value = raw, reason = "";
    if (empty(raw)) value = "";
    else if (f.type === "text") value = typeof raw === "boolean" ? String(raw).toUpperCase() : String(raw).trim();
    else if (f.type === "boolean") {
      const s = digits(raw).trim().toLowerCase();
      if (["true", "yes", "y", "1", "نعم", "صحيح", "صح", "✓", "✔", "☑", "on", "x"].includes(s)) value = true;
      else if (["false", "no", "n", "0", "لا", "خطأ", "خاطئ", "✗", "✘", "☐", "off"].includes(s)) value = false;
      else reason = "Not a recognizable yes/no value";
    } else if (f.type === "date" || f.type === "datetime") {
      value = dateValue(raw, f);
      if (value == null) reason = "Not a recognizable date";
    } else {
      value = parseNumber(raw);
      if (value == null) reason = f.type === "percentage" ? "Not a valid percentage" : "Not a valid number";
      else if (f.type === "integer") value = value - Math.floor(value) === .5 ? Math.floor(value) + Math.abs(Math.floor(value) % 2) : Math.round(value);
      else if (f.type === "percentage" && (/[%٪]\s*$/.test(raw) || f.percent_scale === "whole" ||
          (f.percent_scale === "auto" && Math.abs(value) > 1))) value /= 100;
    }
    return { ok: !reason, value: reason ? raw : value, reason };
  }

  function formatCellValue(value, spec, lang = "en") {
    if (empty(value)) return "";
    if (!spec) return String(value);
    const f = normalize(spec);
    const result = coerceValue(value, f);
    if (!result.ok) return String(value);
    let out;
    if (f.type === "text") return String(value);
    else if (f.type === "boolean") {
      const pair = f.bool_style === "check" ? ["✓", "✗"] : f.bool_style === "true_false"
        ? (lang === "ar" ? ["صح", "خطأ"] : ["TRUE", "FALSE"]) : (lang === "ar" ? ["نعم", "لا"] : ["Yes", "No"]);
      return pair[result.value ? 0 : 1];
    } else if (f.type === "date" || f.type === "datetime") {
      const [date, time] = result.value.split(" ");
      const [y, m, d] = date.split("-");
      return f.date_format.replace("YYYY", y).replace("MM", m).replace("DD", d) + (time ? " " + time : "");
    } else {
      const n = f.type === "percentage" ? result.value * 100 : result.value;
      const precision = f.type === "integer" ? 0 : f.decimals;
      out = Math.abs(n).toLocaleString("en-US", { useGrouping: f.thousands, minimumFractionDigits: precision, maximumFractionDigits: precision });
      if (f.type === "currency" && f.currency_symbol) {
        const gap = f.currency_symbol.length === 1 && !/\p{L}/u.test(f.currency_symbol) ? "" : " ";
        out = f.currency_position === "suffix" ? out + gap + f.currency_symbol : f.currency_symbol + gap + out;
      }
      if (f.type === "percentage") out += "%";
      out = f.custom_prefix + out + f.custom_suffix;
      if (n < 0 && Math.abs(n) >= .5 * 10 ** -precision) out = f.negative_style === "parens" ? "(" + out + ")" : "-" + out;
    }
    return out;
  }

  function getExcelNumFmt(spec) {
    if (!spec) return "General";
    const f = normalize(spec);
    const quote = s => s ? '"' + String(s).replace(/"/g, "") + '"' : "";
    let code;
    if (f.type === "text") return "@";
    else if (f.type === "boolean") return "General";
    else if (f.type === "date" || f.type === "datetime") return f.date_format.toLowerCase() + (f.type === "datetime" ? " hh:mm" : "");
    else {
      const dp = f.type === "integer" ? 0 : f.decimals;
      code = (f.thousands ? "#,##0" : "0") + (dp ? "." + "0".repeat(dp) : "");
      if (f.type === "percentage") code += "%";
      if (f.type === "currency" && f.currency_symbol) code = f.currency_position === "suffix" ? code + " " + quote(f.currency_symbol) : quote(f.currency_symbol) + code;
    }
    code = quote(f.custom_prefix) + code + quote(f.custom_suffix);
    return f.negative_style === "parens" && ["number", "integer", "currency", "percentage"].includes(f.type) ? code + ";(" + code + ")" : code;
  }

  function fromExcelFormat(code, sample) {
    if ((!code || code === "General") && !(sample instanceof Date)) return null;
    const mask = String(code || "").split(";")[0];
    const tokens = mask.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, "");
    if (sample instanceof Date || /[yd]/i.test(tokens)) {
      const t = tokens.trim().toLowerCase();
      const date_format = t.startsWith("m") ? "MM/DD/YYYY" : t.startsWith("d") ? "DD/MM/YYYY" : t.startsWith("yyyy/") ? "YYYY/MM/DD" : "YYYY-MM-DD";
      return normalize({ type: /[hs]/i.test(tokens) ? "datetime" : "date", date_format });
    }
    if (tokens === "@") return normalize({ type: "text" });
    if (typeof sample !== "number" || !/[0#]/.test(tokens)) return null;
    const decimals = (tokens.match(/\.([0#]+)/)?.[1] || "").length;
    const spec = { type: decimals ? "number" : "integer", decimals, thousands: tokens.includes(","), negative_style: /;[^;]*\(/.test(code) ? "parens" : "minus" };
    if (tokens.includes("%")) return normalize({ ...spec, type: "percentage", percent_scale: "fraction" });
    const symbol = mask.match(/\[\$([^\]\-]+)/)?.[1] || mask.match(/US\$|[$€£¥]|د\.ع|ر\.س|د\.إ|USD|IQD|SAR|EUR|AED|GBP/i)?.[0];
    if (symbol) Object.assign(spec, { type: "currency", currency_symbol: symbol, currency_position: mask.indexOf(symbol) < mask.search(/[0#]/) ? "prefix" : "suffix" });
    return normalize(spec);
  }

  function previewColumnFormat(rows, column, spec, opts = {}) {
    const f = normalize(spec), samples = [], failed_samples = [];
    let non_empty_rows = 0, failed_count = 0, numeric = 0, dates = 0, booleans = 0;
    rows.forEach((row, index) => {
      const before = (row.values || row)[column] ?? "";
      const row_id = row._id ?? index + 1;
      const { ok, value, reason } = coerceValue(before, f);
      if (!empty(before)) {
        non_empty_rows++;
        if (parseNumber(before) != null) numeric++;
        if (dateValue(before, defaults)) dates++;
        if (typeof before === "boolean") booleans++;
        if (!ok) {
          failed_count++;
          if (failed_samples.length < 10) failed_samples.push({ row_id, raw: before, reason });
        }
      }
      let after_raw = opts.convert_values === false ? before : value;
      if (!ok && opts.convert_values !== false) {
        if (["blank", "empty", "clear"].includes(opts.on_error)) after_raw = "";
        if (opts.on_error === "default") after_raw = coerceValue(opts.default_value ?? "", f).value;
      }
      const display = f.type === "percentage" && opts.convert_values !== false ? { ...f, percent_scale: "fraction" } : f;
      if (!empty(before) && samples.length < (opts.sample_limit ?? 12)) samples.push({ row_id, before, after_raw,
        after_display: ok || opts.convert_values === false ? formatCellValue(after_raw, display, opts.lang) : String(after_raw), ok });
    });
    const inferred_type = opts.inferred_type || (non_empty_rows && numeric >= .8 * non_empty_rows ? "number"
      : non_empty_rows && dates >= .8 * non_empty_rows ? "date" : non_empty_rows && booleans >= .8 * non_empty_rows ? "boolean" : "text");
    return { column, inferred_type, target_type: f.type, total_rows: rows.length, non_empty_rows,
      convertible_count: non_empty_rows - failed_count, failed_count, failed_samples, samples, excel_num_fmt: getExcelNumFmt(f) };
  }

  root.SheetFormat = { TYPES, CURRENCY_PRESETS, parseNumber, coerceValue, formatCellValue, getExcelNumFmt, previewColumnFormat, normalize, fromExcelFormat };
  if (typeof module !== "undefined" && module.exports) module.exports = root.SheetFormat;
})(typeof window !== "undefined" ? window : globalThis);
