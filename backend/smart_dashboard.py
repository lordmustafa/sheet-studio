"""Smart single-sheet dashboard engine.

Live filtering (search / filters / slicers / date range / numeric range), smart ranked KPIs,
cross-filtered slicer definitions, auto-recommended or custom charts (12 chart types), and
deterministic bilingual insights. Response shape follows FROZEN_CONTRACTS.md section 4.
"""

from __future__ import annotations

import math
import re
import statistics
from datetime import date, datetime
from typing import TYPE_CHECKING, Any, Optional

from backend.column_formats import _to_datetime, format_display
from backend.workbook_store import _is_numeric_type, _to_number, is_rate_column

if TYPE_CHECKING:  # pragma: no cover
    from backend.workbook_store import SheetData, WorkbookStore

CHART_TYPES = (
    "bar", "hbar", "line", "area", "pie", "donut", "scatter",
    "stacked_bar", "grouped_bar", "histogram", "funnel", "radar",
)
AGGS = ("sum", "avg", "count", "min", "max", "median", "count_unique")
ADDITIVE_AGGS = ("sum", "count", "count_unique")
TONES = ("emerald", "blue", "violet", "amber", "rose", "cyan")
EMPTY_LABEL = "(فارغ)"
OTHER_LABEL = "أخرى / Other"
DATE_TYPES = ("date", "datetime")

_ID_NAME_RE = re.compile(
    r"(\bid\b|\bcode\b|\bno\b|رقم|رمز|كود|phone|mobile|هاتف|جوال|\bzip\b|postal|\byear\b|سنة|المرجع|reference|\bref\b)",
    re.IGNORECASE,
)
_CODE_VALUE_RE = re.compile(r"^[A-Za-z]{1,6}[-_]?\d+$")
_TIER0_RE = re.compile(
    r"(amount|total|\bnet\b|revenue|sales|turnover|مبلغ|صافي|إجمالي|اجمالي|مبيعات|إيراد|ايراد|المبيعات|المصروفات|رصيد|balance)",
    re.IGNORECASE,
)
_UNIT_PRICE_RE = re.compile(r"(unit\s*price|price|سعر|\bunit\b|الوحدة)", re.IGNORECASE)
_TIER1_RE = re.compile(r"(price|salary|cost|wage|fee|سعر|راتب|رواتب|تكلفة|كلفة|أجر|رسوم|حوافز)", re.IGNORECASE)


# --- Small helpers ---


def _r(v: Optional[float], nd: int = 4) -> Optional[float]:
    if v is None:
        return None
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    out = round(float(v), nd)
    return int(out) if float(out).is_integer() else out


def _pct(part: float, whole: float) -> Optional[float]:
    if not whole:
        return None
    return round(part / whole * 100.0, 1)


def _fmt(v: Optional[float]) -> str:
    if v is None:
        return "—"
    if float(v).is_integer():
        return f"{v:,.0f}"
    if abs(v) >= 1000:
        return f"{v:,.0f}" if abs(v) >= 100000 else f"{v:,.2f}"
    return f"{v:,.2f}".rstrip("0").rstrip(".")


def _blank(v: Any) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def _label(v: Any) -> str:
    if _blank(v):
        return EMPTY_LABEL
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _iso(v: Any) -> Optional[str]:
    if _blank(v) or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return m.group(0)
    try:
        dt = _to_datetime(v, {"date_format": "YYYY-MM-DD"})
    except Exception:  # pragma: no cover - defensive
        dt = None
    return dt.strftime("%Y-%m-%d") if dt else None


def _aggregate(agg: str, nums: list[float], count: int, uniques: Optional[set[str]] = None) -> float:
    if agg == "count":
        return float(count)
    if agg == "count_unique":
        return float(len(uniques or set()))
    if not nums:
        return 0.0
    if agg == "sum":
        return float(sum(nums))
    if agg == "avg":
        return sum(nums) / len(nums)
    if agg == "min":
        return float(min(nums))
    if agg == "max":
        return float(max(nums))
    if agg == "median":
        return float(statistics.median(nums))
    return float(sum(nums))


def _pearson(xs: list[float], ys: list[float]) -> Optional[float]:
    n = len(xs)
    if n < 3:
        return None
    mx, my = sum(xs) / n, sum(ys) / n
    sxx = sum((x - mx) ** 2 for x in xs)
    syy = sum((y - my) ** 2 for y in ys)
    if sxx <= 0 or syy <= 0:
        return None
    sxy = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    r = sxy / math.sqrt(sxx * syy)
    return max(-1.0, min(1.0, r))


# --- Column profiling ---


class _Profile:
    """Column roles for one sheet (computed on ALL rows so choices are stable while filtering)."""

    def __init__(self, sheet: "SheetData") -> None:
        self.sheet = sheet
        self.types = sheet.infer_column_types()
        rows = sheet.rows
        self.distinct: dict[str, int] = {}
        self.non_empty: dict[str, int] = {}
        for col in sheet.columns:
            vals = [r["values"].get(col) for r in rows if not _blank(r["values"].get(col))]
            self.non_empty[col] = len(vals)
            self.distinct[col] = len({_label(v) for v in vals})

        self.date_cols = [c for c in sheet.columns if self.types.get(c) in DATE_TYPES]
        self.numeric_cols = [c for c in sheet.columns if _is_numeric_type(self.types.get(c))]
        self.metric_cols = self._rank_metrics([c for c in self.numeric_cols if not self._is_id_numeric(c)])
        self.category_cols = self._rank_categories()
        self.text_cols = [
            c for c in sheet.columns
            if not _is_numeric_type(self.types.get(c)) and self.types.get(c) not in DATE_TYPES
        ]

    def nums(self, col: str, rows: Optional[list[dict[str, Any]]] = None) -> list[float]:
        src = self.sheet.rows if rows is None else rows
        out = []
        for r in src:
            n = _to_number(r["values"].get(col))
            if n is not None:
                out.append(n)
        return out

    def _is_id_numeric(self, col: str) -> bool:
        if _ID_NAME_RE.search(col) and not _TIER0_RE.search(col) and not _TIER1_RE.search(col):
            return True
        vals = self.nums(col)
        if len(vals) >= 5 and all(float(v).is_integer() for v in vals) and len(set(vals)) == len(vals):
            if all(b > a for a, b in zip(vals, vals[1:])):
                return True
        return False

    def _rank_metrics(self, cols: list[str]) -> list[str]:
        def key(col: str) -> tuple[int, float]:
            fmt = self.sheet.column_formats.get(col)
            vals = self.nums(col)
            total = abs(sum(vals)) if vals else 0.0
            if is_rate_column(col, fmt):
                return (3, -total)
            if _TIER0_RE.search(col):
                return (0, -total)
            if _TIER1_RE.search(col) or (fmt and fmt.get("type") == "currency"):
                return (1, -total)
            cv = 0.0
            if len(vals) >= 2:
                mean = sum(vals) / len(vals)
                if mean:
                    cv = abs(statistics.pstdev(vals) / mean)
            return (2, -cv)

        return sorted(cols, key=key)

    def _is_code_like(self, col: str) -> bool:
        if _ID_NAME_RE.search(col):
            return True
        sample = [r["values"].get(col) for r in self.sheet.rows[:200] if not _blank(r["values"].get(col))]
        if not sample:
            return False
        hits = sum(1 for v in sample if _CODE_VALUE_RE.match(str(v).strip()))
        return hits / len(sample) >= 0.8

    def is_category_candidate(self, col: str) -> bool:
        if col not in self.sheet.columns:
            return False
        t = self.types.get(col)
        if _is_numeric_type(t) or t in DATE_TYPES or t == "email":
            return False
        d, n = self.distinct.get(col, 0), self.non_empty.get(col, 0)
        if d < 2 or d > 25:
            return False
        if n and d / n > 0.9 and d > 10:
            return False
        return True

    def _rank_categories(self) -> list[str]:
        cands = [c for c in self.sheet.columns if self.is_category_candidate(c)]

        def key(col: str) -> tuple[float, int]:
            d = self.distinct[col]
            penalty = 10.0 if self._is_code_like(col) else 0.0
            return (penalty + abs(d - 6), self.sheet.columns.index(col))

        return sorted(cands, key=key)


# --- Filtering ---


def _norm_slicers(sheet: "SheetData", slicers: Any) -> dict[str, set[str]]:
    out: dict[str, set[str]] = {}
    if not isinstance(slicers, dict):
        return out
    for col, vals in slicers.items():
        if col not in sheet.columns or vals in (None, "", []):
            continue
        if not isinstance(vals, (list, tuple, set)):
            vals = [vals]
        sel = {str(v).strip() for v in vals if v is not None}
        if sel:
            out[col] = sel
    return out


def _apply_post_filters(
    rows: list[dict[str, Any]],
    slicers: dict[str, set[str]],
    date_range: Optional[dict[str, Any]],
    numeric_range: Optional[dict[str, Any]],
    sheet: "SheetData",
    skip_slicer: Optional[str] = None,
) -> list[dict[str, Any]]:
    out = rows
    for col, sel in slicers.items():
        if col == skip_slicer:
            continue
        out = [r for r in out if _label(r["values"].get(col)) in sel or (
            _blank(r["values"].get(col)) and ("" in sel or EMPTY_LABEL in sel))]

    if isinstance(date_range, dict) and date_range.get("column") in sheet.columns:
        dcol = date_range["column"]
        lo = _iso(date_range.get("from")) if not _blank(date_range.get("from")) else None
        hi = _iso(date_range.get("to")) if not _blank(date_range.get("to")) else None
        if lo or hi:
            kept = []
            for r in out:
                iso = _iso(r["values"].get(dcol))
                if iso is None:
                    continue
                if lo and iso < lo:
                    continue
                if hi and iso > hi:
                    continue
                kept.append(r)
            out = kept

    if isinstance(numeric_range, dict) and numeric_range.get("column") in sheet.columns:
        ncol = numeric_range["column"]
        lo_n = _to_number(numeric_range.get("min")) if not _blank(numeric_range.get("min")) else None
        hi_n = _to_number(numeric_range.get("max")) if not _blank(numeric_range.get("max")) else None
        if lo_n is not None or hi_n is not None:
            kept = []
            for r in out:
                n = _to_number(r["values"].get(ncol))
                if n is None:
                    continue
                if lo_n is not None and n < lo_n:
                    continue
                if hi_n is not None and n > hi_n:
                    continue
                kept.append(r)
            out = kept
    return out


# --- Grouping ---


def _group(
    rows: list[dict[str, Any]], x_col: str, y_col: str, agg: str, key_fn: Any = None
) -> tuple[list[dict[str, Any]], float]:
    """Group rows by x and aggregate y. Returns (items unsorted, grand_total across ALL groups)."""
    buckets: dict[str, dict[str, Any]] = {}
    order: list[str] = []
    all_nums: list[float] = []
    all_uniques: set[str] = set()
    for r in rows:
        raw_x = r["values"].get(x_col)
        key = key_fn(raw_x) if key_fn else _label(raw_x)
        if key is None:
            continue
        b = buckets.get(key)
        if b is None:
            b = {"nums": [], "count": 0, "uniq": set()}
            buckets[key] = b
            order.append(key)
        b["count"] += 1
        if y_col:
            yv = r["values"].get(y_col)
            n = _to_number(yv)
            if n is not None:
                b["nums"].append(n)
                all_nums.append(n)
            if not _blank(yv):
                b["uniq"].add(_label(yv))
                all_uniques.add(_label(yv))
    items = [
        {
            "label": k,
            "value": _aggregate(agg, buckets[k]["nums"], buckets[k]["count"], buckets[k]["uniq"]),
            "count": buckets[k]["count"],
        }
        for k in order
    ]
    if agg in ("sum", "count"):
        grand = sum(it["value"] for it in items)
    elif agg == "count_unique":
        grand = float(len(all_uniques))
    else:
        grand = _aggregate(agg, all_nums, len(rows), all_uniques)
    return items, grand


def _finish_items(items: list[dict[str, Any]], grand: float, agg: str) -> list[dict[str, Any]]:
    additive_total = sum(it["value"] for it in items) if agg in ADDITIVE_AGGS else 0.0
    out = []
    for it in items:
        out.append(
            {
                "label": it["label"],
                "value": _r(it["value"]),
                "count": it["count"],
                "share_pct": _pct(it["value"], additive_total) if agg in ADDITIVE_AGGS else None,
            }
        )
    return out


def _sort_desc(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return sorted(items, key=lambda it: (-it["value"], it["label"]))


def _natural_key(label: str) -> tuple[int, Any]:
    n = _to_number(label)
    if n is not None:
        return (0, n)
    return (1, label.lower())


# --- Titles ---


def _titles(ctype: str, x: str, y: str, series: str, agg: str) -> tuple[str, str]:
    if ctype == "scatter":
        return f"{y} مقابل {x}", f"{y} vs {x}"
    if ctype == "histogram":
        return f"توزيع {y or x}", f"Distribution of {y or x}"
    if agg == "count" or not y:
        y_ar, y_en = "عدد السجلات", "Record count"
    elif agg == "avg":
        y_ar, y_en = f"متوسط {y}", f"Average {y}"
    elif agg == "count_unique":
        y_ar, y_en = f"عدد {y} الفريدة", f"Unique {y}"
    elif agg in ("min", "max", "median"):
        names = {"min": ("أدنى", "Min"), "max": ("أعلى", "Max"), "median": ("وسيط", "Median")}[agg]
        y_ar, y_en = f"{names[0]} {y}", f"{names[1]} {y}"
    else:
        y_ar, y_en = y, y
    if ctype in ("line", "area"):
        return f"اتجاه {y_ar} حسب {x}", f"{y_en} trend by {x}"
    if ctype in ("stacked_bar", "grouped_bar") and series:
        return f"{y_ar} حسب {x} و{series}", f"{y_en} by {x} and {series}"
    if ctype in ("pie", "donut"):
        return f"حصة {y_ar} حسب {x}", f"Share of {y_en} by {x}"
    return f"{y_ar} حسب {x}", f"{y_en} by {x}"


# --- Chart builder ---


def _empty_chart(spec: dict[str, Any]) -> dict[str, Any]:
    return {
        "id": spec["id"],
        "title_ar": "",
        "title_en": "",
        "type": spec["type"],
        "x_col": spec["x_col"],
        "y_col": spec["y_col"],
        "series_col": spec["series_col"],
        "agg": spec["agg"],
        "limit": spec["limit"],
        "grand_total": None,
        "items": [],
        "series": [],
        "labels": [],
        "points": [],
        "bins": [],
        "x_label": spec["x_col"],
        "y_label": spec["y_col"],
    }


def _normalize_spec(raw: dict[str, Any], idx: int) -> dict[str, Any]:
    ctype = str(raw.get("type") or "bar").strip().lower()
    if ctype not in CHART_TYPES:
        raise ValueError(f"Unsupported chart type '{ctype}'. Allowed: {', '.join(CHART_TYPES)}.")
    y_col = str(raw.get("y_col") or "").strip()
    agg = str(raw.get("agg") or "").strip().lower() or ("sum" if y_col else "count")
    if agg not in AGGS:
        agg = "sum"
    if not y_col and agg != "count":
        agg = "count"
    try:
        limit = int(raw.get("limit") or 12)
    except (TypeError, ValueError):
        limit = 12
    return {
        "id": str(raw.get("id") or f"c{idx + 1}"),
        "title": str(raw.get("title") or "").strip(),
        "type": ctype,
        "x_col": str(raw.get("x_col") or "").strip(),
        "y_col": y_col,
        "series_col": str(raw.get("series_col") or "").strip(),
        "agg": agg,
        "limit": max(1, min(limit, 50)),
    }


def _date_key_fn(rows: list[dict[str, Any]], col: str) -> tuple[Any, str]:
    isos = [i for i in (_iso(r["values"].get(col)) for r in rows) if i]
    if not isos:
        return (lambda v: _iso(v)[:7] if _iso(v) else None), "month"
    lo, hi = min(isos), max(isos)
    try:
        span = (datetime.strptime(hi, "%Y-%m-%d") - datetime.strptime(lo, "%Y-%m-%d")).days
    except ValueError:
        span = 999
    if span <= 62:
        return (lambda v: _iso(v)), "day"
    return (lambda v: _iso(v)[:7] if _iso(v) else None), "month"


def _build_chart(spec: dict[str, Any], rows: list[dict[str, Any]], prof: _Profile) -> dict[str, Any]:
    sheet = prof.sheet
    chart = _empty_chart(spec)
    ctype, x, y, s_col, agg, limit = (
        spec["type"], spec["x_col"], spec["y_col"], spec["series_col"], spec["agg"], spec["limit"]
    )
    if spec["title"]:
        chart["title_ar"] = chart["title_en"] = spec["title"]
    else:
        chart["title_ar"], chart["title_en"] = _titles(ctype, x, y, s_col, agg)

    def fail(msg: str) -> dict[str, Any]:
        chart["error"] = msg
        return chart

    if ctype == "histogram":
        col = y or x
        if col not in sheet.columns:
            return fail(f"Column '{col}' not found.")
        vals = prof.nums(col, rows)
        chart["x_col"], chart["y_col"], chart["agg"] = col, col, "count"
        chart["x_label"], chart["y_label"] = col, "count"
        if not spec["title"]:
            chart["title_ar"], chart["title_en"] = _titles("histogram", col, col, "", "count")
        chart["grand_total"] = len(vals)
        if not vals:
            return chart
        lo, hi = min(vals), max(vals)
        uniq = len(set(vals))
        k = int(math.ceil(math.log2(len(vals)) + 1))
        k = max(5, min(k, 20))
        k = max(1, min(k, uniq))
        if hi == lo:
            k = 1
        width = (hi - lo) / k if k else 1.0
        counts = [0] * k
        for v in vals:
            i = int((v - lo) / width) if width else 0
            counts[min(max(i, 0), k - 1)] += 1
        total = len(vals)
        for i in range(k):
            b_lo = lo + i * width
            b_hi = hi if i == k - 1 else lo + (i + 1) * width
            label = f"{_fmt(_r(b_lo, 2))}–{_fmt(_r(b_hi, 2))}"
            share = _pct(counts[i], total)
            chart["bins"].append({"label": label, "min": _r(b_lo), "max": _r(b_hi), "count": counts[i], "share_pct": share})
            chart["items"].append(
                {"label": label, "value": counts[i], "count": counts[i], "min": _r(b_lo), "max": _r(b_hi), "share_pct": share}
            )
        return chart

    if ctype == "scatter":
        if x not in sheet.columns or y not in sheet.columns:
            return fail("Scatter requires valid numeric x_col and y_col.")
        label_col = x if not _is_numeric_type(prof.types.get(x)) else next(
            (c for c in prof.text_cols if c not in (x, y)), None
        )
        chart["x_label"], chart["y_label"] = x, y
        pts = []
        for r in rows:
            xv, yv = _to_number(r["values"].get(x)), _to_number(r["values"].get(y))
            if xv is None or yv is None:
                continue
            pts.append({
                "x": _r(xv), "y": _r(yv),
                "label": _label(r["values"].get(label_col)) if label_col else str(r["_id"]),
                "row_id": r["_id"],
            })
            if len(pts) >= 500:
                break
        chart["points"] = pts
        chart["grand_total"] = len(pts)
        if len(pts) >= 3:
            rr = _pearson([p["x"] for p in pts], [p["y"] for p in pts])
            chart["correlation"] = _r(rr, 3) if rr is not None else None
        return chart

    if x not in sheet.columns:
        return fail(f"Column '{x}' not found.")
    if y and y not in sheet.columns:
        return fail(f"Column '{y}' not found.")
    if agg not in ("count", "count_unique") and y and not prof.nums(y, sheet.rows[:400]):
        return fail(f"Column '{y}' has no numeric values for '{agg}'.")

    if ctype in ("stacked_bar", "grouped_bar"):
        x_items, grand = _group(rows, x, y, agg)
        x_items = _sort_desc(x_items)
        chart["grand_total"] = _r(grand)
        top_x = [it["label"] for it in x_items[:limit]]
        chart["labels"] = top_x
        chart["items"] = _finish_items(x_items, grand, agg)[:limit]
        if not s_col or s_col not in sheet.columns:
            if s_col:
                chart["error"] = f"Column '{s_col}' not found."
            chart["series"] = [{"name": y or "Count", "values": [it["value"] for it in chart["items"]]}]
            return chart
        s_items, _ = _group(rows, s_col, y, agg)
        s_items = _sort_desc(s_items)
        top_s = [it["label"] for it in s_items[:8]]
        has_other = len(s_items) > 8
        top_x_set = set(top_x)
        cells: dict[tuple[str, str], dict[str, Any]] = {}
        for r in rows:
            xl = _label(r["values"].get(x))
            if xl not in top_x_set:
                continue
            sl = _label(r["values"].get(s_col))
            if sl not in top_s:
                if not has_other:
                    continue
                sl = OTHER_LABEL
            c = cells.setdefault((xl, sl), {"nums": [], "count": 0, "uniq": set()})
            c["count"] += 1
            if y:
                yv = r["values"].get(y)
                n = _to_number(yv)
                if n is not None:
                    c["nums"].append(n)
                if not _blank(yv):
                    c["uniq"].add(_label(yv))
        names = top_s + ([OTHER_LABEL] if has_other else [])
        series = []
        for name in names:
            values = []
            for xl in top_x:
                c = cells.get((xl, name))
                values.append(_r(_aggregate(agg, c["nums"], c["count"], c["uniq"])) if c else 0)
            series.append({"name": name, "values": values})
        chart["series"] = series
        return chart

    if ctype in ("line", "area"):
        is_date = prof.types.get(x) in DATE_TYPES
        key_fn = None
        if is_date:
            key_fn, grain = _date_key_fn(rows, x)
            chart["grain"] = grain
        items, grand = _group(rows, x, y, agg, key_fn=key_fn)
        items = sorted(items, key=lambda it: _natural_key(it["label"]))
        finished = _finish_items(items, grand, agg)
        if is_date:
            finished = finished[-366:]
        else:
            finished = finished[:limit]
        chart["items"] = finished
        chart["labels"] = [it["label"] for it in finished]
        chart["grand_total"] = _r(grand)
        return chart

    # bar, hbar, pie, donut, funnel, radar
    items, grand = _group(rows, x, y, agg)
    items = _sort_desc(items)
    finished = _finish_items(items, grand, agg)  # shares across ALL groups, BEFORE limit
    chart["grand_total"] = _r(grand)
    if ctype in ("pie", "donut") and len(finished) > limit and agg in ("sum", "count"):
        head, rest = finished[: limit - 1] if limit > 1 else finished[:1], finished[(limit - 1) if limit > 1 else 1:]
        other_val = sum(it["value"] or 0 for it in rest)
        head.append({
            "label": OTHER_LABEL,
            "value": _r(other_val),
            "count": sum(it["count"] for it in rest),
            "share_pct": _pct(other_val, grand) if grand else None,
        })
        finished = head
    else:
        finished = finished[:limit]
    chart["items"] = finished
    chart["labels"] = [it["label"] for it in finished]
    return chart


# --- Auto chart recommendations ---


def _auto_specs(prof: _Profile, rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    cats, dates, metrics = prof.category_cols, prof.date_cols, prof.metric_cols
    cols = prof.sheet.columns
    primary = metrics[0] if metrics else ""
    rate = bool(primary) and is_rate_column(primary, prof.sheet.column_formats.get(primary))
    agg_p = ("avg" if rate else "sum") if primary else "count"
    share_agg = "sum" if primary and not rate else "count"
    share_y = primary if share_agg == "sum" else ""
    first_col = cols[0] if cols else ""
    specs: list[dict[str, Any]] = []

    def add(ctype: str, x: str, y: str, agg: str, series: str = "", limit: int = 12) -> None:
        specs.append({"id": f"auto_{len(specs) + 1}", "type": ctype, "x_col": x, "y_col": y,
                      "series_col": series, "agg": agg if y else "count", "limit": limit, "title": ""})

    # 1) Category breakdown
    if cats:
        c0 = cats[0]
        labels = {_label(r["values"].get(c0)) for r in prof.sheet.rows}
        long_labels = labels and (sum(len(lb) for lb in labels) / len(labels) > 14)
        add("hbar" if (prof.distinct[c0] > 8 or long_labels) else "bar", c0, primary, agg_p)
    elif primary:
        add("histogram", primary, primary, "count")
    else:
        add("bar", first_col, "", "count")

    # 2) Time trend (or second category share)
    used_share_col = None
    if dates:
        add("area", dates[0], primary, agg_p, limit=50)
    elif len(cats) >= 2:
        add("donut", cats[1], share_y, share_agg, limit=8)
        used_share_col = cats[1]
    elif primary and len(metrics) >= 2:
        add("scatter", metrics[1], primary, "sum")
    else:
        add("donut", cats[0] if cats else first_col, "", "count", limit=8)
        used_share_col = cats[0] if cats else first_col

    # 3) Share pie/donut of another category
    share_col = next((c for c in cats[1:] if c != used_share_col), None) or (cats[0] if cats else (cols[1] if len(cols) > 1 else first_col))
    s_type = "pie" if prof.distinct.get(share_col, 0) <= 5 else "donut"
    if used_share_col and s_type == "donut" and specs[-1]["type"] == "donut":
        s_type = "pie"
    add(s_type, share_col, share_y, share_agg, limit=8)

    # 4) Distribution / relationship
    best_pair = None
    if primary:
        best_r = 0.0
        for other in metrics[1:]:
            xs, ys = [], []
            for r in rows:
                a, b = _to_number(r["values"].get(other)), _to_number(r["values"].get(primary))
                if a is not None and b is not None:
                    xs.append(a)
                    ys.append(b)
            if len(xs) >= 8:
                rr = _pearson(xs, ys)
                if rr is not None and abs(rr) >= 0.6 and abs(rr) > best_r:
                    best_r, best_pair = abs(rr), other
    already = {s["type"] for s in specs}
    if best_pair and "scatter" not in already:
        add("scatter", best_pair, primary, "sum")
    elif primary and "histogram" not in already:
        add("histogram", primary, primary, "count")
    elif len(cats) >= 2:
        add("stacked_bar", cats[0], primary, agg_p, series=cats[1], limit=10)
    else:
        add("funnel" if cats else "bar", cats[0] if cats else first_col, "", "count")
    return specs[:4]


# --- KPIs ---


def _format_kpi(value: Optional[float], col: Optional[str], sheet: "SheetData", lang: str, agg: str) -> str:
    if value is None:
        return "—"
    spec = sheet.column_formats.get(col) if col else None
    if spec and agg not in ("count", "count_unique"):
        try:
            return format_display(value, spec, lang)
        except Exception:  # pragma: no cover - defensive
            pass
    text = _fmt(value)
    if col and not spec and agg == "avg" and re.search(r"[%٪]", col):
        text += "%"
    return text


def _build_kpis(prof: _Profile, rows: list[dict[str, Any]], total: int, lang: str) -> list[dict[str, Any]]:
    sheet = prof.sheet
    filtered = len(rows)
    ratio = _pct(filtered, total) if total else 0.0
    ratio_txt = _fmt(ratio if ratio is not None else 0.0)
    kpis: list[dict[str, Any]] = [
        {
            "id": "kpi_rows",
            "label_ar": "السجلات المفلترة",
            "label_en": "Filtered Rows",
            "value": filtered,
            "formatted": _fmt(filtered),
            "sub_ar": f"من أصل {_fmt(total)} سجل ({ratio_txt}%)",
            "sub_en": f"of {_fmt(total)} total rows ({ratio_txt}%)",
            "column": None,
            "agg": "count",
            "tone": TONES[0],
        }
    ]

    def tone() -> str:
        return TONES[len(kpis) % len(TONES)]

    metrics = prof.metric_cols
    chosen = list(metrics[:3])
    # Make sure a formatted percentage / rate column (e.g. "نسبة الإنجاز %") gets a KPI slot
    first_rate = next((c for c in metrics[3:] if is_rate_column(c, sheet.column_formats.get(c))), None)
    if first_rate and not any(is_rate_column(c, sheet.column_formats.get(c)) for c in chosen):
        chosen.append(first_rate)
    for col in chosen:
        if len(kpis) >= 6:
            break
        vals = prof.nums(col, rows)
        rate = is_rate_column(col, sheet.column_formats.get(col))
        # Rates and unit prices are averaged (summing them is meaningless)
        averaged = rate or bool(_UNIT_PRICE_RE.search(col) and not _TIER0_RE.search(col))
        if not vals:
            value, avg = None, None
        else:
            avg = sum(vals) / len(vals)
            value = avg if averaged else sum(vals)
        agg = "avg" if averaged else "sum"
        if averaged:
            lo = _format_kpi(min(vals), col, sheet, lang, "avg") if vals else "—"
            hi = _format_kpi(max(vals), col, sheet, lang, "avg") if vals else "—"
            sub_ar, sub_en = f"الأدنى {lo} · الأعلى {hi}", f"min {lo} · max {hi}"
            label_ar, label_en = f"متوسط {col}", f"Average {col}"
        else:
            avg_txt = _format_kpi(avg, col, sheet, lang, "avg")
            sub_ar, sub_en = f"متوسط {avg_txt} لكل سجل", f"avg {avg_txt} per row"
            label_ar, label_en = f"إجمالي {col}", f"Total {col}"
        kpis.append({
            "id": f"kpi_{agg}_{col}",
            "label_ar": label_ar,
            "label_en": label_en,
            "value": _r(value),
            "formatted": _format_kpi(_r(value), col, sheet, lang, agg),
            "sub_ar": sub_ar,
            "sub_en": sub_en,
            "column": col,
            "agg": agg,
            "tone": tone(),
        })

    # Average of the primary additive metric
    primary = metrics[0] if metrics else None
    if primary and len(kpis) < 6 and not is_rate_column(primary, sheet.column_formats.get(primary)):
        vals = prof.nums(primary, rows)
        if vals:
            avg = sum(vals) / len(vals)
            med = statistics.median(vals)
            med_txt = _format_kpi(med, primary, sheet, lang, "avg")
            kpis.append({
                "id": f"kpi_avg_{primary}",
                "label_ar": f"متوسط {primary}",
                "label_en": f"Average {primary}",
                "value": _r(avg),
                "formatted": _format_kpi(_r(avg), primary, sheet, lang, "avg"),
                "sub_ar": f"الوسيط {med_txt}",
                "sub_en": f"median {med_txt}",
                "column": primary,
                "agg": "avg",
                "tone": tone(),
            })

    # Distinct count of the top category
    if prof.category_cols and len(kpis) < 6:
        cat = prof.category_cols[0]
        counts: dict[str, int] = {}
        for r in rows:
            v = r["values"].get(cat)
            if _blank(v):
                continue
            lb = _label(v)
            counts[lb] = counts.get(lb, 0) + 1
        top = max(counts.items(), key=lambda kv: (kv[1], kv[0]))[0] if counts else "—"
        top_cnt = counts.get(top, 0)
        kpis.append({
            "id": f"kpi_count_unique_{cat}",
            "label_ar": f"عدد {cat} الفريدة",
            "label_en": f"Unique {cat}",
            "value": len(counts),
            "formatted": _fmt(len(counts)),
            "sub_ar": f"الأكثر: {top} ({top_cnt})",
            "sub_en": f"Top: {top} ({top_cnt})",
            "column": cat,
            "agg": "count_unique",
            "tone": tone(),
        })
    return kpis[:6]


# --- Insights ---


def _build_insights(prof: _Profile, rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    sheet = prof.sheet
    out: list[dict[str, Any]] = []
    if not rows:
        return out
    metrics = prof.metric_cols
    primary = metrics[0] if metrics else None
    primary_rate = bool(primary) and is_rate_column(primary, sheet.column_formats.get(primary))
    metric_ar = primary if primary and not primary_rate else "السجلات"
    metric_en = primary if primary and not primary_rate else "records"
    agg = "sum" if primary and not primary_rate else "count"
    y = primary if agg == "sum" else ""

    # 1) Concentration / Pareto
    for cat in prof.category_cols[:2]:
        items, grand = _group(rows, cat, y, agg)
        items = [it for it in _sort_desc(items) if it["label"] != EMPTY_LABEL]
        if len(items) < 2 or not grand or grand <= 0:
            continue
        top = items[0]
        share = _pct(top["value"], grand) or 0.0
        if share >= 40.0:
            out.append({
                "severity": "positive",
                "category": "concentration",
                "title_ar": f"تركّز مرتفع في {top['label']}",
                "title_en": f"High concentration in {top['label']}",
                "detail_ar": f"تستحوذ {top['label']} على {share}% من إجمالي {metric_ar} ({cat})",
                "detail_en": f"{top['label']} accounts for {share}% of total {metric_en} ({cat})",
                "filter_hint": {"column": cat, "value": top["label"]},
            })
            break
        if len(items) >= 5:
            k = max(1, math.ceil(len(items) * 0.2))
            top_share = _pct(sum(it["value"] for it in items[:k]), grand) or 0.0
            if top_share >= 80.0:
                out.append({
                    "severity": "info",
                    "category": "pareto",
                    "title_ar": f"قاعدة باريتو في {cat}",
                    "title_en": f"Pareto pattern in {cat}",
                    "detail_ar": f"أعلى {k} قيم من {len(items)} تمثل {top_share}% من {metric_ar}",
                    "detail_en": f"Top {k} of {len(items)} values drive {top_share}% of {metric_en}",
                    "filter_hint": {"column": cat, "value": top["label"]},
                })
                break

    # 2) IQR outliers on the primary metric
    if primary:
        vals = prof.nums(primary, rows)
        if len(vals) >= 8:
            q1, _q2, q3 = statistics.quantiles(vals, n=4, method="inclusive")
            iqr = q3 - q1
            if iqr > 0:
                lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
                outs = sorted((v for v in vals if v < lo or v > hi), key=lambda v: -abs(v))
                if outs:
                    ex = "، ".join(_fmt(_r(v, 2)) for v in outs[:3])
                    ex_en = ", ".join(_fmt(_r(v, 2)) for v in outs[:3])
                    out.append({
                        "severity": "warning",
                        "category": "outliers",
                        "title_ar": f"{len(outs)} قيمة شاذة في {primary}",
                        "title_en": f"{len(outs)} outlier(s) in {primary}",
                        "detail_ar": f"قيم خارج النطاق الطبيعي ({_fmt(_r(lo, 2))} – {_fmt(_r(hi, 2))}) مثل: {ex}",
                        "detail_en": f"Values outside the normal range ({_fmt(_r(lo, 2))} – {_fmt(_r(hi, 2))}), e.g. {ex_en}",
                        "filter_hint": None,
                    })

    # 3) Missing values
    n = len(rows)
    missing = []
    for col in sheet.columns:
        empty = sum(1 for r in rows if _blank(r["values"].get(col)))
        pct = empty / n * 100.0
        if pct > 10.0:
            missing.append((pct, col, empty))
    for pct, col, empty in sorted(missing, key=lambda t: (-t[0], t[1]))[:2]:
        p = round(pct, 1)
        out.append({
            "severity": "warning",
            "category": "missing",
            "title_ar": f"قيم ناقصة في {col}",
            "title_en": f"Missing values in {col}",
            "detail_ar": f"{empty} سجل فارغ ({p}%) في عمود {col}",
            "detail_en": f"{empty} empty rows ({p}%) in column {col}",
            "filter_hint": None,
        })

    # 4) Strongest correlation between metrics
    best: Optional[tuple[float, str, str, int]] = None
    cand = metrics[:8]
    for i, a in enumerate(cand):
        for b in cand[i + 1:]:
            xs, ys = [], []
            for r in rows:
                va, vb = _to_number(r["values"].get(a)), _to_number(r["values"].get(b))
                if va is not None and vb is not None:
                    xs.append(va)
                    ys.append(vb)
            if len(xs) < 8:
                continue
            rr = _pearson(xs, ys)
            if rr is not None and abs(rr) >= 0.6 and (best is None or abs(rr) > abs(best[0])):
                best = (rr, a, b, len(xs))
    if best:
        rr, a, b, cnt = best
        r_txt = f"{rr:.2f}"
        direction_ar = "طردية" if rr > 0 else "عكسية"
        direction_en = "positive" if rr > 0 else "negative"
        out.append({
            "severity": "info",
            "category": "correlation",
            "title_ar": f"علاقة {direction_ar} قوية بين {a} و{b}",
            "title_en": f"Strong {direction_en} correlation between {a} and {b}",
            "detail_ar": f"معامل الارتباط r = {r_txt} على {cnt} سجل",
            "detail_en": f"Pearson r = {r_txt} across {cnt} rows",
            "filter_hint": None,
        })

    # 5) Month-over-month trend
    if prof.date_cols:
        dcol = prof.date_cols[0]
        months: dict[str, float] = {}
        for r in rows:
            iso = _iso(r["values"].get(dcol))
            if not iso:
                continue
            key = iso[:7]
            if y:
                v = _to_number(r["values"].get(y))
                if v is None:
                    continue
                months[key] = months.get(key, 0.0) + v
            else:
                months[key] = months.get(key, 0.0) + 1
        ordered = sorted(months.items())
        if len(ordered) >= 2:
            (pm, pv), (lm, lv) = ordered[-2], ordered[-1]
            if pv:
                change = round((lv - pv) / abs(pv) * 100.0, 1)
                if change > 5:
                    sev, t_ar, t_en = "positive", f"نمو {metric_ar} في {lm}", f"{metric_en} grew in {lm}"
                elif change < -5:
                    sev, t_ar, t_en = "warning", f"تراجع {metric_ar} في {lm}", f"{metric_en} declined in {lm}"
                else:
                    sev, t_ar, t_en = "info", f"استقرار {metric_ar} في {lm}", f"{metric_en} stable in {lm}"
                out.append({
                    "severity": sev,
                    "category": "trend",
                    "title_ar": t_ar,
                    "title_en": t_en,
                    "detail_ar": f"تغير بنسبة {change}% مقارنة بـ {pm} ({_fmt(_r(pv, 2))} ← {_fmt(_r(lv, 2))})",
                    "detail_en": f"{change:+}% vs {pm} ({_fmt(_r(pv, 2))} → {_fmt(_r(lv, 2))})",
                    "filter_hint": None,
                })
    return out[:8]


# --- Slicers ---


def _build_slicers(
    prof: _Profile,
    base_rows: list[dict[str, Any]],
    slicers: dict[str, set[str]],
    date_range: Optional[dict[str, Any]],
    numeric_range: Optional[dict[str, Any]],
) -> list[dict[str, Any]]:
    sheet = prof.sheet
    cols: list[str] = list(slicers.keys())
    for c in prof.category_cols:
        if len(cols) >= 4:
            break
        if c not in cols:
            cols.append(c)
    defs = []
    for col in cols:
        cross = _apply_post_filters(base_rows, slicers, date_range, numeric_range, sheet, skip_slicer=col)
        counts: dict[str, int] = {}
        for r in cross:
            lb = _label(r["values"].get(col))
            counts[lb] = counts.get(lb, 0) + 1
        sel = slicers.get(col, set())
        for s in sel:
            counts.setdefault(s, 0)
        ordered = sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))
        opts = ordered[:30]
        shown = {k for k, _ in opts}
        opts += [(k, v) for k, v in ordered[30:] if k in sel and k not in shown]
        defs.append({
            "column": col,
            "type": "category",
            "options": [{"value": k, "count": v, "selected": k in sel} for k, v in opts],
        })
    return defs


# --- Entry point ---


def compute_smart_dashboard(
    store: "WorkbookStore", sheet_name: str, request: Optional[dict[str, Any]] = None
) -> dict[str, Any]:
    req = dict(request or {})
    with store._lock:
        sheet = store._get_sheet(sheet_name)

        # Validate chart types up-front (only invalid TYPE raises)
        raw_specs = req.get("chart_specs") or []
        if not isinstance(raw_specs, list):
            raw_specs = []
        specs = [_normalize_spec(s if isinstance(s, dict) else {}, i) for i, s in enumerate(raw_specs)]

        lang = str(req.get("lang") or "ar")
        prof = _Profile(sheet)
        total = len(sheet.rows)

        filters = req.get("filters") or []
        base_rows = store._apply_filters_and_sort(
            sheet, str(req.get("search") or ""), filters if isinstance(filters, list) else [],
            str(req.get("filter_logic") or "and"),
        )
        slicers = _norm_slicers(sheet, req.get("slicers"))
        date_range = req.get("date_range") if isinstance(req.get("date_range"), dict) else None
        numeric_range = req.get("numeric_range") if isinstance(req.get("numeric_range"), dict) else None
        rows = _apply_post_filters(base_rows, slicers, date_range, numeric_range, sheet)

        # Date slicer bounds (unfiltered)
        date_slicer = None
        d_col = date_range.get("column") if date_range and date_range.get("column") in sheet.columns else None
        d_col = d_col or (prof.date_cols[0] if prof.date_cols else None)
        if d_col:
            isos = [i for i in (_iso(r["values"].get(d_col)) for r in sheet.rows) if i]
            date_slicer = {"column": d_col, "min": min(isos) if isos else None, "max": max(isos) if isos else None}

        # Numeric slicer bounds (unfiltered)
        numeric_slicer = None
        n_col = numeric_range.get("column") if numeric_range and numeric_range.get("column") in sheet.columns else None
        n_col = n_col or (prof.metric_cols[0] if prof.metric_cols else (prof.numeric_cols[0] if prof.numeric_cols else None))
        if n_col:
            nums = prof.nums(n_col)
            numeric_slicer = {"column": n_col, "min": _r(min(nums)) if nums else None, "max": _r(max(nums)) if nums else None}

        if not specs:
            specs = [_normalize_spec(s, i) for i, s in enumerate(_auto_specs(prof, rows))]
        charts = [_build_chart(spec, rows, prof) for spec in specs]

        return {
            "sheet": sheet.name,
            "total_rows": total,
            "filtered_rows": len(rows),
            "filter_ratio_pct": (_pct(len(rows), total) or 0.0) if total else 0.0,
            "kpis": _build_kpis(prof, rows, total, lang),
            "slicer_defs": _build_slicers(prof, base_rows, slicers, date_range, numeric_range),
            "date_slicer": date_slicer,
            "numeric_slicer": numeric_slicer,
            "charts": charts,
            "insights": _build_insights(prof, rows),
        }
