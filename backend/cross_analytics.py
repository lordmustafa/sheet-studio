"""Cross-sheet workbook statistics & analytics.

Computes a workbook-level health score, per-sheet comparison, auto-detected key
relationships (foreign keys with orphan detection), shared columns, metric comparison,
chart datasets and deterministic bilingual (AR/EN) insights.

Response schema: FROZEN_CONTRACTS.md section 3 (`/api/workbook/cross-analytics`).
"""

from __future__ import annotations

import math
import re
import statistics
from typing import TYPE_CHECKING, Any, Optional

from backend.workbook_store import (
    ISO_DATE_RE,
    SheetData,
    _has_arabic,
    _is_numeric_type,
    _to_number,
    is_rate_column,
)

if TYPE_CHECKING:  # pragma: no cover
    from backend.workbook_store import WorkbookStore

MAX_SET_VALUES = 50_000
MAX_RELATIONSHIPS = 30
MAX_INSIGHTS = 12

HEALTH_WEIGHTS = {
    "completeness": 30.0,
    "type_consistency": 20.0,
    "uniqueness": 15.0,
    "key_integrity": 15.0,
    "header_quality": 10.0,
    "outlier_stability": 10.0,
}
HEALTH_LABELS = {
    "completeness": ("الاكتمال", "Completeness"),
    "type_consistency": ("اتساق الأنواع", "Type Consistency"),
    "uniqueness": ("عدم التكرار", "Uniqueness"),
    "key_integrity": ("سلامة المفاتيح", "Key Integrity"),
    "header_quality": ("جودة العناوين", "Header Quality"),
    "outlier_stability": ("استقرار القيم", "Outlier Stability"),
}

ID_HINT_RE = re.compile(r"(\bid\b|_id\b|\bcode\b|\bno\b|\bnum\b|#|\bkey\b|\bref|رقم|رمز|كود|معرف|مرجع)", re.IGNORECASE)
AUTO_HEADER_RE = re.compile(r"^column \d+$", re.IGNORECASE)
DUP_HEADER_RE = re.compile(r" \(\d+\)$")
# Ordered by priority: earlier keywords win when picking a sheet's primary metric
PRIMARY_KEYWORDS = [
    "فعلي", "actual", "صافي", "net", "اجمالي", "total", "مبلغ", "amount", "المبيعات", "sales",
    "revenue", "ايراد", "الراتب", "salary", "قيمه", "value", "بيع", "price", "cost", "تكلفه",
]

_AR_FOLD = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ٱ": "ا", "ة": "ه", "ى": "ي", "ـ": None})
_AR_DIACRITICS_RE = re.compile(r"[ً-ٰٟ]")
SEVERITY_RANK = {"critical": 0, "warning": 1, "positive": 2, "info": 3}


# --- Small helpers ---


def normalize_col_name(name: str) -> str:
    s = _AR_DIACRITICS_RE.sub("", str(name or "")).translate(_AR_FOLD)
    s = re.sub(r"[_\-]+", " ", s.strip().lower())
    return re.sub(r"\s+", " ", s).strip()


def _norm_key(val: Any) -> str:
    if val is None or val == "":
        return ""
    num = _to_number(val)
    if num is not None and float(num).is_integer():
        return str(int(num))
    return str(val).strip().lower()


def _r(val: Optional[float], nd: int = 4) -> Optional[float]:
    if val is None:
        return None
    try:
        f = float(val)
    except (TypeError, ValueError):
        return None
    if math.isnan(f) or math.isinf(f):
        return None
    out = round(f, nd)
    return int(out) if out.is_integer() and abs(out) < 1e15 else out


def _is_blank(v: Any) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def _agg(values: list[Any], agg: str) -> Optional[float]:
    non_empty = [v for v in values if not _is_blank(v)]
    if agg == "count":
        return float(len(non_empty))
    if agg == "count_unique":
        return float(len({_norm_key(v) for v in non_empty}))
    nums = [n for n in (_to_number(v) for v in non_empty) if n is not None]
    if not nums:
        return None
    if agg == "sum":
        return sum(nums)
    if agg == "avg":
        return sum(nums) / len(nums)
    if agg == "min":
        return min(nums)
    if agg == "max":
        return max(nums)
    if agg == "median":
        return statistics.median(nums)
    return sum(nums)


def _value_kind(v: Any) -> str:
    if isinstance(v, bool):
        return "bool"
    if _to_number(v) is not None:
        return "number"
    if isinstance(v, str) and ISO_DATE_RE.match(v.strip()):
        return "date"
    return "text"


# --- Per-sheet profiling ---


def _profile_sheet(sheet: SheetData) -> dict[str, Any]:
    rows = sheet.rows
    n_rows = len(rows)
    cols = list(sheet.columns)
    col_types = sheet.infer_column_types()

    filled = 0
    col_values: dict[str, list[Any]] = {}
    for col in cols:
        vals = [r["values"].get(col) for r in rows]
        col_values[col] = vals
        filled += sum(1 for v in vals if not _is_blank(v))
    total_cells = n_rows * len(cols)
    completeness = (filled / total_cells * 100.0) if total_cells else (100.0 if n_rows == 0 and cols else 0.0)

    # Full-row duplicates
    seen: set[tuple[str, ...]] = set()
    dup_rows = 0
    for r in rows:
        key = tuple(str(r["values"].get(c, "")).strip().lower() for c in cols)
        if key in seen:
            dup_rows += 1
        else:
            seen.add(key)

    numeric_cols = [c for c in cols if _is_numeric_type(col_types.get(c))]
    date_cols = [c for c in cols if col_types.get(c) in ("date", "datetime")]

    # Column-level stats
    col_info: dict[str, dict[str, Any]] = {}
    type_shares: list[float] = []
    outlier_count = 0
    numeric_value_count = 0
    for col in cols:
        non_empty = [v for v in col_values[col] if not _is_blank(v)]
        norm_vals = [_norm_key(v) for v in non_empty[:MAX_SET_VALUES]]
        distinct = set(norm_vals)
        uniq_ratio = (len(distinct) / len(norm_vals)) if norm_vals else 0.0
        nums = [n for n in (_to_number(v) for v in non_empty) if n is not None]
        all_int = bool(nums) and len(nums) == len(non_empty) and all(float(n).is_integer() for n in nums)
        ctype = col_types.get(col, "text")
        is_numeric = _is_numeric_type(ctype)
        id_like_numeric = is_numeric and all_int and bool(ID_HINT_RE.search(col))
        keyable = (
            ctype not in ("date", "datetime", "boolean")
            and (not is_numeric or id_like_numeric)
            and len(distinct) >= 2
        )
        col_info[col] = {
            "type": ctype,
            "non_empty": len(non_empty),
            "distinct": distinct,
            "unique_ratio": uniq_ratio,
            "is_unique": bool(norm_vals) and len(distinct) == len(norm_vals),
            "keyable": keyable,
            "is_key": keyable and uniq_ratio >= 0.95,
        }

        if non_empty:
            kinds: dict[str, int] = {}
            for v in non_empty:
                k = _value_kind(v)
                kinds[k] = kinds.get(k, 0) + 1
            type_shares.append(max(kinds.values()) / len(non_empty))

        if is_numeric and not is_rate_column(col, sheet.column_formats.get(col)) and len(nums) >= 4:
            numeric_value_count += len(nums)
            try:
                q1, _q2, q3 = statistics.quantiles(nums, n=4)
            except statistics.StatisticsError:
                continue
            iqr = q3 - q1
            if iqr > 0:
                lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
                outlier_count += sum(1 for n in nums if n < lo or n > hi)

    category_cols: list[str] = []
    cat_cap = min(30, max(2, int(n_rows * 0.6)))
    for col in cols:
        info = col_info[col]
        if info["type"] in ("text",) and not info["is_key"] and not ID_HINT_RE.search(col) and 2 <= len(info["distinct"]) <= cat_cap:
            category_cols.append(col)

    # Primary metric: preferred business keyword, else the biggest additive numeric column
    primary_col: Optional[str] = None
    candidates = [
        c for c in numeric_cols
        if not is_rate_column(c, sheet.column_formats.get(c))
        and not ID_HINT_RE.search(c)
        and any(_to_number(v) is not None for v in col_values[c])
    ]
    if candidates:
        def score(c: str) -> tuple[int, float]:
            folded = normalize_col_name(c)
            kw_rank = next((i for i, kw in enumerate(PRIMARY_KEYWORDS) if kw in folded), len(PRIMARY_KEYWORDS))
            total = _agg(col_values[c], "sum") or 0.0
            return (kw_rank, -abs(total))

        primary_col = min(candidates, key=score)

    primary_stats: dict[str, Optional[float]] = {k: None for k in ("sum", "avg", "median", "min", "max")}
    if primary_col:
        for k in primary_stats:
            primary_stats[k] = _r(_agg(col_values[primary_col], k))

    headers_ok = sum(
        1 for c in cols
        if str(c).strip() and not AUTO_HEADER_RE.match(str(c).strip()) and not DUP_HEADER_RE.search(str(c))
    )

    type_consistency = (sum(type_shares) / len(type_shares)) if type_shares else 1.0
    uniqueness = 1.0 - (dup_rows / n_rows) if n_rows else 1.0
    sheet_health = (completeness / 100.0) * 50 + uniqueness * 25 + type_consistency * 25 if n_rows else 0.0

    return {
        "sheet": sheet,
        "name": sheet.name,
        "row_count": n_rows,
        "col_count": len(cols),
        "total_cells": total_cells,
        "filled_cells": filled,
        "completeness_pct": round(completeness, 1),
        "duplicate_rows": dup_rows,
        "numeric_cols": numeric_cols,
        "date_cols": date_cols,
        "category_cols": category_cols,
        "primary_col": primary_col,
        "primary_stats": primary_stats,
        "col_values": col_values,
        "col_info": col_info,
        "type_shares": type_shares,
        "outlier_count": outlier_count,
        "numeric_value_count": numeric_value_count,
        "headers_ok": headers_ok,
        "sheet_health": int(round(max(0.0, min(100.0, sheet_health)))),
    }


# --- Relationships ---


def _name_similarity(a: str, b: str) -> float:
    na, nb = normalize_col_name(a), normalize_col_name(b)
    if na == nb:
        return 1.0
    if na and nb and (na in nb or nb in na):
        return 0.6
    ta, tb = set(na.split()), set(nb.split())
    if ta & tb:
        return 0.35 if (ID_HINT_RE.search(a) and ID_HINT_RE.search(b)) else 0.25
    return 0.0


def _detect_relationships(profiles: list[dict[str, Any]]) -> list[dict[str, Any]]:
    found: list[dict[str, Any]] = []
    for to_p in profiles:
        for to_col, to_info in to_p["col_info"].items():
            if not to_info["is_key"]:
                continue
            to_keys = to_info["distinct"]
            for from_p in profiles:
                if from_p["name"] == to_p["name"]:
                    continue
                for from_col, from_info in from_p["col_info"].items():
                    if not from_info["keyable"]:
                        continue
                    from_unique = from_info["distinct"]
                    matched = len(from_unique & to_keys)
                    if matched < 2:
                        continue
                    containment = matched / len(from_unique)
                    if containment < 0.6:
                        continue
                    orphan_rows = 0
                    orphan_samples: list[str] = []
                    orphan_seen: set[str] = set()
                    for raw in from_p["col_values"][from_col][:MAX_SET_VALUES]:
                        if _is_blank(raw):
                            continue
                        nk = _norm_key(raw)
                        if nk not in to_keys:
                            orphan_rows += 1
                            if nk not in orphan_seen and len(orphan_samples) < 5:
                                orphan_seen.add(nk)
                                orphan_samples.append(str(raw).strip())
                    sim = _name_similarity(from_col, to_col)
                    confidence = containment * 60 + sim * 25 + to_info["unique_ratio"] * 15
                    found.append(
                        {
                            "from_sheet": from_p["name"],
                            "from_col": from_col,
                            "to_sheet": to_p["name"],
                            "to_col": to_col,
                            "matched_keys": matched,
                            "from_unique": len(from_unique),
                            "to_unique": len(to_keys),
                            "overlap_pct": round(containment * 100, 1),
                            "cardinality": "1:1" if from_info["is_unique"] else "N:1",
                            "orphan_count": orphan_rows,
                            "orphan_samples": orphan_samples,
                            "confidence": int(round(max(0.0, min(100.0, confidence)))),
                            "_from_rows": from_info["non_empty"],
                        }
                    )

    # Deduplicate symmetric pairs (A.x <-> B.y): keep the stronger direction
    best: dict[tuple[tuple[str, str], tuple[str, str]], dict[str, Any]] = {}
    for rel in found:
        a = (rel["from_sheet"], rel["from_col"])
        b = (rel["to_sheet"], rel["to_col"])
        pair = (a, b) if a <= b else (b, a)
        cur = best.get(pair)
        if cur is None or (rel["overlap_pct"], rel["confidence"]) > (cur["overlap_pct"], cur["confidence"]):
            best[pair] = rel
    rels = sorted(
        best.values(),
        key=lambda r: (-r["confidence"], -r["overlap_pct"], r["from_sheet"], r["from_col"], r["to_sheet"]),
    )
    return rels[:MAX_RELATIONSHIPS]


# --- Main entry point ---


def compute_cross_analytics(
    store: "WorkbookStore",
    sheets: Optional[list[str]] = None,
    metric_requests: Optional[list[dict[str, Any]]] = None,
    include_dashboards: bool = False,
) -> dict[str, Any]:
    with store._lock:
        all_sheets: dict[str, SheetData] = dict(store.sheets)
        wanted = [s for s in (sheets or []) if s in all_sheets]
        selected = [all_sheets[s] for s in wanted] if wanted else list(all_sheets.values())
        selected = [s for s in selected if include_dashboards or not s.is_dashboard]

        profiles = [_profile_sheet(s) for s in selected]
        use_ar = any(_has_arabic(s.name) for s in all_sheets.values()) or not all_sheets

        total_rows = sum(p["row_count"] for p in profiles)
        total_columns = sum(p["col_count"] for p in profiles)
        total_cells = sum(p["total_cells"] for p in profiles)
        dup_total = sum(p["duplicate_rows"] for p in profiles)
        with_rows = [p for p in profiles if p["row_count"] > 0]
        avg_completeness = (
            sum(p["completeness_pct"] for p in with_rows) / len(with_rows) if with_rows else 0.0
        )

        relationships = _detect_relationships(profiles)

        # --- Health score ---
        breakdown = {k: 0.0 for k in HEALTH_WEIGHTS}
        if total_rows > 0:
            all_shares = [s for p in with_rows for s in p["type_shares"]]
            type_consistency = sum(all_shares) / len(all_shares) if all_shares else 1.0
            if relationships:
                ints = [1.0 - (r["orphan_count"] / r["_from_rows"]) if r["_from_rows"] else 1.0 for r in relationships]
                key_integrity = sum(ints) / len(ints)
            else:
                key_integrity = 1.0
            total_headers = sum(p["col_count"] for p in profiles)
            header_quality = sum(p["headers_ok"] for p in profiles) / total_headers if total_headers else 1.0
            num_vals = sum(p["numeric_value_count"] for p in profiles)
            outlier_share = sum(p["outlier_count"] for p in profiles) / num_vals if num_vals else 0.0
            ratios = {
                "completeness": avg_completeness / 100.0,
                "type_consistency": type_consistency,
                "uniqueness": 1.0 - dup_total / total_rows,
                "key_integrity": key_integrity,
                "header_quality": header_quality,
                "outlier_stability": 1.0 - outlier_share,
            }
            for k, w in HEALTH_WEIGHTS.items():
                breakdown[k] = round(w * max(0.0, min(1.0, ratios[k])), 1)
        health_score = int(round(max(0.0, min(100.0, sum(breakdown.values())))))

        # --- Sheets comparison ---
        sheets_comparison = []
        for p in profiles:
            st = p["primary_stats"]
            sheets_comparison.append(
                {
                    "name": p["name"],
                    "row_count": p["row_count"],
                    "col_count": p["col_count"],
                    "completeness_pct": p["completeness_pct"],
                    "duplicate_rows": p["duplicate_rows"],
                    "numeric_cols": p["numeric_cols"],
                    "primary_metric_col": p["primary_col"],
                    "primary_metric_sum": st["sum"],
                    "primary_metric_avg": st["avg"],
                    "primary_metric_median": st["median"],
                    "primary_metric_min": st["min"],
                    "primary_metric_max": st["max"],
                    "date_cols": p["date_cols"],
                    "category_cols": p["category_cols"],
                    "health_score": p["sheet_health"],
                }
            )

        # --- Shared columns ---
        groups: dict[str, list[dict[str, str]]] = {}
        display_name: dict[str, str] = {}
        order: list[str] = []
        for p in profiles:
            seen_here: set[str] = set()
            for col in p["sheet"].columns:
                norm = normalize_col_name(col)
                if not norm or norm in seen_here or AUTO_HEADER_RE.match(norm):
                    continue
                seen_here.add(norm)
                if norm not in groups:
                    groups[norm] = []
                    display_name[norm] = str(col).strip()
                    order.append(norm)
                groups[norm].append({"sheet": p["name"], "column": col})
        shared_columns = [
            {"normalized": display_name[n], "occurrences": groups[n]}
            for n in order
            if len({o["sheet"] for o in groups[n]}) >= 2
        ]
        shared_columns.sort(key=lambda g: -len(g["occurrences"]))

        # --- Metric comparison ---
        metric_comparison: list[dict[str, Any]] = []
        valid_aggs = ("sum", "avg", "count", "min", "max", "median", "count_unique")
        if metric_requests:
            for req in metric_requests:
                if not isinstance(req, dict):
                    continue
                sh = all_sheets.get(str(req.get("sheet", "")))
                col = req.get("column")
                if sh is None or col not in sh.columns:
                    continue
                agg = str(req.get("agg") or "sum").lower()
                if agg not in valid_aggs:
                    agg = "sum"
                vals = [r["values"].get(col) for r in sh.rows]
                metric_comparison.append(
                    {
                        "label": f"{sh.name} · {col} ({agg.upper()})",
                        "sheet": sh.name,
                        "column": col,
                        "agg": agg,
                        "value": _r(_agg(vals, agg)),
                        "row_count": len(sh.rows),
                    }
                )
        else:
            for p in profiles:
                col = p["primary_col"]
                if not col:
                    continue
                agg = "avg" if is_rate_column(col, p["sheet"].column_formats.get(col)) else "sum"
                metric_comparison.append(
                    {
                        "label": f"{p['name']} · {col} ({agg.upper()})",
                        "sheet": p["name"],
                        "column": col,
                        "agg": agg,
                        "value": _r(_agg(p["col_values"][col], agg)),
                        "row_count": p["row_count"],
                    }
                )

        # --- Charts ---
        health_radar = []
        for k, w in HEALTH_WEIGHTS.items():
            ar, en = HEALTH_LABELS[k]
            health_radar.append(
                {"label_ar": ar, "label_en": en, "label": ar if use_ar else en, "value": round(breakdown[k] / w * 100, 1)}
            )
        charts = {
            "rows_by_sheet": [{"label": p["name"], "value": p["row_count"]} for p in profiles],
            "completeness_by_sheet": [{"label": p["name"], "value": p["completeness_pct"]} for p in profiles],
            "primary_totals_by_sheet": [
                {
                    "label": f"{p['name']} ({p['primary_col']})",
                    "value": p["primary_stats"]["sum"] or 0,
                    "sheet": p["name"],
                    "column": p["primary_col"],
                }
                for p in profiles
                if p["primary_col"]
            ],
            "health_radar": health_radar,
        }

        insights = _build_insights(profiles, relationships, health_score, total_rows)

        public_rels = [{k: v for k, v in r.items() if not k.startswith("_")} for r in relationships]

        return {
            "workbook_summary": {
                "sheet_count": len(all_sheets),
                "analyzed_sheets": len(profiles),
                "total_rows": total_rows,
                "total_columns": total_columns,
                "total_cells": total_cells,
                "avg_completeness_pct": round(avg_completeness, 1),
                "duplicate_rows_total": dup_total,
                "health_score": health_score,
                "health_breakdown": breakdown,
            },
            "sheets_comparison": sheets_comparison,
            "relationships": public_rels,
            "shared_columns": shared_columns,
            "metric_comparison": metric_comparison,
            "charts": charts,
            "insights": insights,
        }


# --- Insights ---


def _fmt_int(n: Any) -> str:
    try:
        return f"{int(n):,}"
    except (TypeError, ValueError):
        return str(n)


def _build_insights(
    profiles: list[dict[str, Any]],
    relationships: list[dict[str, Any]],
    health_score: int,
    total_rows: int,
) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []

    def add(severity: str, category: str, t_ar: str, t_en: str, d_ar: str, d_en: str) -> None:
        out.append(
            {"severity": severity, "category": category, "title_ar": t_ar, "title_en": t_en, "detail_ar": d_ar, "detail_en": d_en}
        )

    if not profiles:
        add("info", "workbook", "لا توجد شيتات للتحليل", "No sheets to analyze",
            "حمّل ملف إكسل أو اختر شيتات لعرض التحليلات المقارنة.",
            "Load a workbook or select sheets to see cross-sheet analytics.")
        return out

    if total_rows > 0:
        if health_score >= 85:
            add("positive", "health", f"صحة بيانات ممتازة ({health_score}/100)", f"Excellent data health ({health_score}/100)",
                "البيانات مكتملة ومتسقة والمفاتيح بين الشيتات سليمة إلى حد كبير.",
                "Data is complete, consistent, and cross-sheet keys are largely intact.")
        elif health_score < 60:
            add("warning", "health", f"صحة البيانات منخفضة ({health_score}/100)", f"Low data health ({health_score}/100)",
                "راجع القيم الفارغة والتكرارات والمفاتيح اليتيمة لتحسين جودة الملف.",
                "Review blanks, duplicates, and orphan keys to improve workbook quality.")
        else:
            add("info", "health", f"صحة البيانات جيدة ({health_score}/100)", f"Good data health ({health_score}/100)",
                "هناك مجال للتحسين في بعض الشيتات.", "There is room for improvement in some sheets.")

    strong = [r for r in relationships if r["overlap_pct"] >= 95 and r["orphan_count"] == 0]
    for r in strong[:3]:
        add("positive", "relationship",
            f"علاقة ربط قوية بين {r['from_sheet']} و{r['to_sheet']}",
            f"Strong relationship detected between {r['from_sheet']} and {r['to_sheet']}",
            f"{r['overlap_pct']}% تطابق على عمود {r['from_col']} ← {r['to_col']} ({r['cardinality']})",
            f"{r['overlap_pct']}% key overlap on {r['from_col']} → {r['to_col']} ({r['cardinality']})")

    orphaned = sorted([r for r in relationships if r["orphan_count"] > 0], key=lambda r: -r["confidence"])
    for r in orphaned[:3]:
        samples = "، ".join(r["orphan_samples"][:3])
        samples_en = ", ".join(r["orphan_samples"][:3])
        add("warning", "orphans",
            f"قيم يتيمة في {r['from_sheet']} · {r['from_col']}",
            f"Orphan keys in {r['from_sheet']} · {r['from_col']}",
            f"{_fmt_int(r['orphan_count'])} صف لا يقابله سجل في {r['to_sheet']} · {r['to_col']} (مثل: {samples})",
            f"{_fmt_int(r['orphan_count'])} row(s) have no match in {r['to_sheet']} · {r['to_col']} (e.g. {samples_en})")

    for p in profiles:
        if p["row_count"] == 0:
            add("info", "empty", f"الشيت {p['name']} فارغ", f"Sheet {p['name']} is empty",
                "لا يحتوي هذا الشيت على أي سجلات بعد.", "This sheet has no data rows yet.")
            continue
        if p["completeness_pct"] < 90:
            sev = "critical" if p["completeness_pct"] < 70 else "warning"
            add(sev, "completeness", f"نقص في اكتمال {p['name']}", f"Incomplete data in {p['name']}",
                f"نسبة اكتمال الخلايا {p['completeness_pct']}% فقط.",
                f"Only {p['completeness_pct']}% of cells are filled.")
        if p["duplicate_rows"] > 0:
            add("warning", "duplicates", f"صفوف مكررة في {p['name']}", f"Duplicate rows in {p['name']}",
                f"تم العثور على {_fmt_int(p['duplicate_rows'])} صف مكرر بالكامل.",
                f"Found {_fmt_int(p['duplicate_rows'])} fully duplicated row(s).")

    with_rows = [p for p in profiles if p["row_count"] > 0]
    if len(with_rows) >= 2:
        largest = max(with_rows, key=lambda p: (p["row_count"], p["name"]))
        share = round(largest["row_count"] / total_rows * 100, 1) if total_rows else 0
        add("info", "size", f"أكبر شيت: {largest['name']}", f"Largest sheet: {largest['name']}",
            f"يحتوي على {_fmt_int(largest['row_count'])} سجل ({share}% من إجمالي السجلات).",
            f"Contains {_fmt_int(largest['row_count'])} rows ({share}% of all rows).")
        best = max(with_rows, key=lambda p: (p["sheet_health"], p["name"]))
        worst = min(with_rows, key=lambda p: (p["sheet_health"], p["name"]))
        if best["name"] != worst["name"] and best["sheet_health"] - worst["sheet_health"] >= 5:
            add("info", "health", f"أفضل جودة: {best['name']} — الأضعف: {worst['name']}",
                f"Best quality: {best['name']} — weakest: {worst['name']}",
                f"درجة الجودة {best['sheet_health']}/100 مقابل {worst['sheet_health']}/100.",
                f"Quality score {best['sheet_health']}/100 vs {worst['sheet_health']}/100.")

    if not relationships and len(with_rows) >= 2:
        add("info", "relationship", "لم يتم اكتشاف علاقات ربط", "No relationships detected",
            "لا توجد أعمدة مفاتيح مشتركة واضحة بين الشيتات المحددة.",
            "No clear shared key columns were found between the selected sheets.")

    out.sort(key=lambda i: SEVERITY_RANK.get(i["severity"], 9))
    return out[:MAX_INSIGHTS]
