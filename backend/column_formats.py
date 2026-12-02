"""Column data-type & display-format engine (ColumnFormatSpec).

Canonical stored values per type:
- number / currency: float or int
- integer: int
- percentage: fraction (0.15 == 15%) once converted; `percent_scale` describes unconverted data
- date: ISO "YYYY-MM-DD" string, datetime: "YYYY-MM-DD HH:MM" string
- boolean: bool
- text: str

The same spec drives the live preview, value conversion, display strings, and the real
Excel `number_format` + native cell types written by openpyxl on export.
"""

from __future__ import annotations

import copy
import re
from datetime import date, datetime, timedelta
from typing import Any, Optional

from backend.workbook_store import SheetData, _coerce_input_value, _to_number

FORMAT_TYPES = ("text", "number", "integer", "currency", "percentage", "date", "datetime", "boolean")
DATE_FORMATS = ("YYYY-MM-DD", "DD/MM/YYYY", "MM/DD/YYYY", "YYYY/MM/DD")
BOOL_STYLES = ("yes_no", "true_false", "check")
PERCENT_SCALES = ("auto", "fraction", "whole")
ON_ERROR = ("keep", "blank", "default")

FORMAT_DEFAULTS: dict[str, Any] = {
    "type": "text",
    "decimals": 2,
    "thousands": True,
    "currency_symbol": "$",
    "currency_position": "prefix",
    "negative_style": "minus",
    "percent_scale": "auto",
    "date_format": "YYYY-MM-DD",
    "bool_style": "yes_no",
    "custom_prefix": "",
    "custom_suffix": "",
}

_TRUE_WORDS = {"true", "yes", "y", "1", "on", "نعم", "صح", "صحيح", "✓", "✔", "☑", "x"}
_FALSE_WORDS = {"false", "no", "n", "0", "off", "لا", "خطأ", "خاطئ", "✗", "✘", "☐", ""}
_DIGIT_TRANS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
_EXCEL_EPOCH = datetime(1899, 12, 30)


# --- Spec normalisation ---


def normalize_format_spec(spec: Optional[dict[str, Any]]) -> dict[str, Any]:
    """Validate a ColumnFormatSpec and fill defaults. Raises ValueError on invalid input."""
    if not isinstance(spec, dict):
        raise ValueError("Format spec must be an object.")
    out = dict(FORMAT_DEFAULTS)
    for key in FORMAT_DEFAULTS:
        if key in spec and spec[key] is not None:
            out[key] = spec[key]
    ftype = str(out["type"]).strip().lower()
    if ftype not in FORMAT_TYPES:
        raise ValueError(f"Unsupported column type '{ftype}'. Allowed: {', '.join(FORMAT_TYPES)}.")
    out["type"] = ftype
    if "decimals" not in spec or spec.get("decimals") is None:
        out["decimals"] = 0 if ftype == "integer" else 2
    try:
        out["decimals"] = max(0, min(int(out["decimals"]), 10))
    except (TypeError, ValueError):
        raise ValueError("decimals must be an integer between 0 and 10.")
    if ftype == "integer":
        out["decimals"] = 0
    out["thousands"] = bool(out["thousands"])
    out["currency_symbol"] = str(out["currency_symbol"] or "")[:12]
    if out["currency_position"] not in ("prefix", "suffix"):
        out["currency_position"] = "prefix"
    if out["negative_style"] not in ("minus", "parens"):
        out["negative_style"] = "minus"
    if out["percent_scale"] not in PERCENT_SCALES:
        out["percent_scale"] = "auto"
    if out["date_format"] not in DATE_FORMATS:
        out["date_format"] = "YYYY-MM-DD"
    if out["bool_style"] not in BOOL_STYLES:
        out["bool_style"] = "yes_no"
    out["custom_prefix"] = str(out["custom_prefix"] or "")[:20]
    out["custom_suffix"] = str(out["custom_suffix"] or "")[:20]
    return out


# --- Excel number formats ---


def _xl_quote(text: str) -> str:
    return '"' + text.replace('"', "") + '"' if text else ""


def get_excel_num_fmt(spec: Optional[dict[str, Any]]) -> str:
    if not spec:
        return "General"
    spec = normalize_format_spec(spec)
    ftype = spec["type"]
    if ftype == "text":
        return "@"
    if ftype == "boolean":
        return "General"
    if ftype in ("date", "datetime"):
        pattern = spec["date_format"].replace("YYYY", "yyyy").replace("DD", "dd").replace("MM", "mm")
        return pattern + (" hh:mm" if ftype == "datetime" else "")

    decimals = spec["decimals"]
    core = "#,##0" if spec["thousands"] else "0"
    if decimals > 0:
        core += "." + "0" * decimals
    if ftype == "percentage":
        core += "%"
    elif ftype == "currency" and spec["currency_symbol"]:
        sym = spec["currency_symbol"]
        core = f"{_xl_quote(sym)}{core}" if spec["currency_position"] == "prefix" else f"{core} {_xl_quote(sym)}"
    positive = f"{_xl_quote(spec['custom_prefix'])}{core}{_xl_quote(spec['custom_suffix'])}"
    if spec["negative_style"] == "parens":
        return f"{positive};({positive})"
    return positive


def spec_from_excel_number_format(num_fmt: Optional[str], sample: Any = None) -> Optional[dict[str, Any]]:
    """Seed a ColumnFormatSpec from an imported openpyxl `number_format` (None for General)."""
    if not num_fmt or num_fmt == "General":
        return None
    from openpyxl.styles.numbers import is_date_format

    fmt = str(num_fmt)
    first = fmt.split(";")[0]
    low = first.lower()
    if isinstance(sample, (datetime, date)) or is_date_format(fmt):
        has_time = bool(re.search(r"h", low))
        stripped = re.sub(r"\[[^\]]*\]", "", low).strip()
        if stripped.startswith("d"):
            dfmt = "DD/MM/YYYY"
        elif stripped.startswith("m"):
            dfmt = "MM/DD/YYYY"
        elif stripped.startswith("yyyy/") or stripped.startswith("yy/"):
            dfmt = "YYYY/MM/DD"
        else:
            dfmt = "YYYY-MM-DD"
        return normalize_format_spec({"type": "datetime" if has_time else "date", "date_format": dfmt})
    if isinstance(sample, bool) or _to_number(sample) is None:
        return None
    if first.strip() == "@":
        return None

    dec_match = re.search(r"\.(0+)", first)
    decimals = len(dec_match.group(1)) if dec_match else 0
    thousands = "," in first
    negative_style = "parens" if re.search(r";\s*[\[\w\]]*\(", fmt) else "minus"

    if "%" in first:
        return normalize_format_spec(
            {"type": "percentage", "decimals": decimals, "thousands": thousands,
             "percent_scale": "fraction", "negative_style": negative_style}
        )

    symbol = None
    m_bracket = re.search(r"\[\$([^\]-]+)", first)
    if m_bracket:
        symbol = m_bracket.group(1).strip()
    else:
        for token in ("US$", "$", "€", "£", "¥", "د.ع", "ر.س", "د.إ", "IQD", "USD", "SAR", "AED", "EUR"):
            if token in first:
                symbol = token
                break
    if symbol:
        digit_pos = min([i for i in (first.find("0"), first.find("#")) if i >= 0] or [0])
        sym_pos = first.find(symbol)
        position = "prefix" if 0 <= sym_pos < digit_pos else "suffix"
        return normalize_format_spec(
            {"type": "currency", "decimals": decimals, "thousands": thousands, "currency_symbol": symbol,
             "currency_position": position, "negative_style": negative_style}
        )
    if not re.search(r"[0#]", first):
        return None
    if decimals == 0:
        return normalize_format_spec({"type": "integer", "thousands": thousands, "negative_style": negative_style})
    return normalize_format_spec(
        {"type": "number", "decimals": decimals, "thousands": thousands, "negative_style": negative_style}
    )


# --- Value coercion ---


def _parse_date_parts(s: str, spec: dict[str, Any]) -> Optional[datetime]:
    s = s.strip().translate(_DIGIT_TRANS)
    if not s:
        return None
    s = s.replace("T", " ")
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        hh, mm, ss = int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0)
        try:
            return datetime(y, mo, d, hh, mm, ss)
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?", s)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        hh, mm, ss = int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0)
        if a > 12 and b <= 12:
            d, mo = a, b
        elif b > 12 and a <= 12:
            mo, d = a, b
        elif spec.get("date_format") == "MM/DD/YYYY":
            mo, d = a, b
        else:
            d, mo = a, b
        try:
            return datetime(y, mo, d, hh, mm, ss)
        except ValueError:
            return None
    for pattern in ("%d %b %Y", "%d %B %Y", "%b %d, %Y", "%B %d, %Y", "%b %d %Y"):
        try:
            return datetime.strptime(s, pattern)
        except ValueError:
            continue
    return None


def _to_datetime(raw: Any, spec: dict[str, Any]) -> Optional[datetime]:
    if isinstance(raw, datetime):
        return raw
    if isinstance(raw, date):
        return datetime(raw.year, raw.month, raw.day)
    if isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        # Excel serial date (1955..2119 range keeps plain numbers like 2026 from being misread)
        if 20000 <= float(raw) <= 80000:
            return _EXCEL_EPOCH + timedelta(days=float(raw))
        return None
    return _parse_date_parts(str(raw), spec)


def resolve_percent_scale(values: list[Any], spec: dict[str, Any]) -> str:
    """Resolve `auto` percent scale for a whole column: any |value| > 1 means 0-100 data."""
    scale = spec.get("percent_scale", "auto")
    if scale != "auto":
        return scale
    for v in values:
        if isinstance(v, str) and v.strip().endswith(("%", "٪")):
            continue
        n = _to_number(v)
        if n is not None and abs(n) > 1:
            return "whole"
    return "fraction"


def coerce_value(raw: Any, spec: dict[str, Any], percent_scale: Optional[str] = None) -> tuple[bool, Any, str]:
    """Convert a raw cell value to the spec's canonical type. Returns (ok, value, reason)."""
    ftype = spec["type"]
    if raw is None or (isinstance(raw, str) and raw.strip() == ""):
        return True, "", ""

    if ftype == "text":
        if isinstance(raw, bool):
            return True, "TRUE" if raw else "FALSE", ""
        if isinstance(raw, float) and raw.is_integer():
            return True, str(int(raw)), ""
        return True, str(raw).strip(), ""

    if ftype in ("number", "currency", "integer"):
        num = _to_number(raw)
        if num is None:
            return False, raw, "Not a valid number"
        if ftype == "integer":
            return True, int(round(num)), ""
        return True, (int(num) if float(num).is_integer() else round(num, 10)), ""

    if ftype == "percentage":
        is_pct_text = isinstance(raw, str) and raw.strip().endswith(("%", "٪"))
        num = _to_number(raw)
        if num is None:
            return False, raw, "Not a valid percentage"
        scale = percent_scale or spec.get("percent_scale", "auto")
        if is_pct_text or scale == "whole" or (scale == "auto" and abs(num) > 1):
            num = num / 100.0
        return True, round(num, 10), ""

    if ftype in ("date", "datetime"):
        dt = _to_datetime(raw, spec)
        if dt is None:
            return False, raw, "Not a recognizable date"
        if ftype == "date":
            return True, dt.strftime("%Y-%m-%d"), ""
        return True, dt.strftime("%Y-%m-%d %H:%M"), ""

    if ftype == "boolean":
        if isinstance(raw, bool):
            return True, raw, ""
        if isinstance(raw, (int, float)) and raw in (0, 1):
            return True, bool(raw), ""
        word = str(raw).strip().lower().translate(_DIGIT_TRANS)
        if word in _TRUE_WORDS:
            return True, True, ""
        if word in _FALSE_WORDS:
            return True, False, ""
        return False, raw, "Not a recognizable yes/no value"

    return True, raw, ""  # pragma: no cover


# --- Display formatting ---


def _group(num_text: str, thousands: bool) -> str:
    if not thousands:
        return num_text
    int_part, _, frac = num_text.partition(".")
    int_part = f"{int(int_part):,}"
    return f"{int_part}.{frac}" if frac else int_part


def format_display(value: Any, spec: Optional[dict[str, Any]], lang: str = "en") -> str:
    """Render a stored value exactly as the spec would display it (mirrors Excel number_format)."""
    if value is None or value == "":
        return ""
    if not spec:
        return str(value)
    spec = normalize_format_spec(spec)
    ftype = spec["type"]
    is_ar = (lang or "en").lower().startswith("ar")

    if ftype == "text":
        return str(value)

    if ftype == "boolean":
        b = value if isinstance(value, bool) else coerce_value(value, spec)[1]
        if not isinstance(b, bool):
            return str(value)
        style = spec["bool_style"]
        if style == "check":
            return "✓" if b else "✗"
        if style == "true_false":
            return ("صح" if b else "خطأ") if is_ar else ("TRUE" if b else "FALSE")
        return ("نعم" if b else "لا") if is_ar else ("Yes" if b else "No")

    if ftype in ("date", "datetime"):
        dt = _to_datetime(value, spec)
        if dt is None:
            return str(value)
        pattern = spec["date_format"].replace("YYYY", "%Y").replace("MM", "%m").replace("DD", "%d")
        text = dt.strftime(pattern)
        return f"{text} {dt.strftime('%H:%M')}" if ftype == "datetime" else text

    num = _to_number(value)
    if num is None:
        return str(value)
    decimals = spec["decimals"]
    if ftype == "percentage":
        scale = spec["percent_scale"]
        if scale == "whole" or (scale == "auto" and abs(num) > 1):
            num = num / 100.0
        num = num * 100.0
    negative = num < 0 and round(abs(num), decimals) != 0
    body = _group(f"{abs(num):.{decimals}f}", spec["thousands"])
    if ftype == "percentage":
        body += "%"
    elif ftype == "currency" and spec["currency_symbol"]:
        sym = spec["currency_symbol"]
        tight = len(sym) == 1 and not sym.isalpha()
        if spec["currency_position"] == "prefix":
            body = f"{sym}{body}" if tight else f"{sym} {body}"
        else:
            body = f"{body}{sym}" if tight else f"{body} {sym}"
    body = f"{spec['custom_prefix']}{body}{spec['custom_suffix']}"
    if negative:
        return f"({body})" if spec["negative_style"] == "parens" else f"-{body}"
    return body


# --- Excel native values ---


def excel_cell_value(value: Any, spec: Optional[dict[str, Any]]) -> Any:
    """Convert a stored value to the native Python object openpyxl should write for this spec."""
    if value is None or value == "" or not spec:
        return value
    ftype = spec.get("type")
    if ftype in ("number", "integer", "currency"):
        num = _to_number(value)
        if num is None:
            return value
        if ftype == "integer" or float(num).is_integer():
            return int(round(num))
        return num
    if ftype == "percentage":
        num = _to_number(value)
        if num is None:
            return value
        scale = spec.get("percent_scale", "auto")
        if scale == "whole" or (scale == "auto" and abs(num) > 1):
            num = num / 100.0
        return num
    if ftype in ("date", "datetime"):
        dt = _to_datetime(value, normalize_format_spec(spec))
        if dt is None:
            return value
        return dt.date() if ftype == "date" else dt
    if ftype == "boolean":
        if isinstance(value, bool):
            return value
        ok, b, _ = coerce_value(value, normalize_format_spec(spec))
        return b if ok and isinstance(b, bool) else value
    if ftype == "text":
        if isinstance(value, bool):
            return "TRUE" if value else "FALSE"
        return str(value) if not isinstance(value, str) else value
    return value


# --- Preview & apply (operate on a SheetData; caller holds the store lock) ---


def _fallback_value(on_error: str, raw: Any, default_value: Any) -> Any:
    if on_error == "blank":
        return ""
    if on_error == "default":
        return _coerce_input_value(default_value)
    return raw


def preview_column_format(
    sheet: SheetData,
    column: str,
    format_spec: dict[str, Any],
    convert_values: bool = True,
    on_error: str = "keep",
    default_value: Any = "",
    lang: str = "en",
    sample_limit: int = 12,
) -> dict[str, Any]:
    if column not in sheet.columns:
        raise KeyError(f"Column '{column}' not found.")
    spec = normalize_format_spec(format_spec)
    on_error = on_error if on_error in ON_ERROR else "keep"
    inferred = sheet.infer_column_types(apply_formats=False).get(column, "text")
    raw_values = [r["values"].get(column) for r in sheet.rows]
    scale = resolve_percent_scale(raw_values, spec) if spec["type"] == "percentage" else None
    display_spec = dict(spec)
    if scale and convert_values:
        display_spec["percent_scale"] = "fraction"

    non_empty = 0
    convertible = 0
    failed = 0
    failed_samples: list[dict[str, Any]] = []
    samples: list[dict[str, Any]] = []
    for row in sheet.rows:
        raw = row["values"].get(column)
        if raw is None or (isinstance(raw, str) and raw.strip() == ""):
            continue
        non_empty += 1
        ok, val, reason = coerce_value(raw, spec, percent_scale=scale)
        if ok:
            convertible += 1
        else:
            failed += 1
            if len(failed_samples) < 10:
                failed_samples.append({"row_id": row["_id"], "raw": raw, "reason": reason})
        if len(samples) < sample_limit:
            if convert_values:
                after_raw = val if ok else _fallback_value(on_error, raw, default_value)
                after_display = format_display(after_raw, display_spec, lang) if ok else str(after_raw)
            else:
                after_raw = raw
                after_display = format_display(raw, spec, lang)
            samples.append(
                {"row_id": row["_id"], "before": raw, "after_raw": after_raw, "after_display": after_display, "ok": ok}
            )

    return {
        "column": column,
        "inferred_type": inferred,
        "target_type": spec["type"],
        "total_rows": len(sheet.rows),
        "non_empty_rows": non_empty,
        "convertible_count": convertible,
        "failed_count": failed,
        "failed_samples": failed_samples,
        "samples": samples,
        "excel_num_fmt": get_excel_num_fmt(display_spec),
        "format": display_spec,
        "resolved_percent_scale": scale,
    }


def apply_column_format(
    sheet: SheetData,
    column: str,
    format_spec: dict[str, Any],
    convert_values: bool = True,
    on_error: str = "keep",
    default_value: Any = "",
) -> dict[str, Any]:
    """Mutate the sheet: store the spec and (optionally) convert values. Caller records undo."""
    if column not in sheet.columns:
        raise KeyError(f"Column '{column}' not found.")
    spec = normalize_format_spec(format_spec)
    on_error = on_error if on_error in ON_ERROR else "keep"
    converted = 0
    failed = 0
    if convert_values:
        raw_values = [r["values"].get(column) for r in sheet.rows]
        scale = resolve_percent_scale(raw_values, spec) if spec["type"] == "percentage" else None
        for row in sheet.rows:
            raw = row["values"].get(column)
            if raw is None or (isinstance(raw, str) and raw.strip() == ""):
                continue
            ok, val, _reason = coerce_value(raw, spec, percent_scale=scale)
            if ok:
                row["values"][column] = val
                converted += 1
            else:
                failed += 1
                row["values"][column] = _fallback_value(on_error, raw, default_value)
        if scale:
            spec["percent_scale"] = "fraction"  # values are canonical fractions now
    sheet.column_formats[column] = copy.deepcopy(spec)
    return {"column": column, "format": spec, "converted_count": converted, "failed_count": failed}
