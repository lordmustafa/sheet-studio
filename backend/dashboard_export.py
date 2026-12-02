"""Save a Smart Dashboard (single sheet) or Cross-Sheet Analytics dashboard as a worksheet.

`save_dashboard_as_sheet` resolves the dashboard snapshot, stores it as a structured sheet in the
WorkbookStore (`is_dashboard=True`, `dashboard_payload=<snapshot>`), and `write_dashboard_worksheet`
renders that sheet on XLSX export as a styled dashboard: title banner, KPI table, chart source
tables and native embedded openpyxl charts (bar / line / area / pie / doughnut / radar / scatter).
"""

from __future__ import annotations

from datetime import datetime
from typing import TYPE_CHECKING, Any, Optional

from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, PieChart, RadarChart, Reference, ScatterChart, Series
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from backend.workbook_store import SheetData, _to_number, set_literal_cell_value

if TYPE_CHECKING:  # pragma: no cover
    from openpyxl.worksheet.worksheet import Worksheet

    from backend.workbook_store import WorkbookStore

COLUMNS_AR = ["القسم", "العنصر / المقياس", "التصنيف / التفاصيل", "القيمة", "النسبة / ملاحظات"]
COLUMNS_EN = ["Section", "Widget / Metric", "Category / Detail", "Value", "Share / Notes"]

MAX_TABLE_ROWS = 50
CHART_ROW_SPAN = 17  # rows occupied by an embedded chart (height 8 cm)

_TXT = {
    "kpis": ("المؤشرات الرئيسية", "Key Metrics"),
    "chart": ("رسم بياني", "Chart"),
    "insights": ("الرؤى الذكية", "Smart Insights"),
    "info": ("معلومات اللوحة", "Dashboard Info"),
    "summary": ("ملخص المصنف", "Workbook Summary"),
    "health": ("مؤشر جودة البيانات", "Data Health"),
    "sheets": ("مقارنة الشيتات", "Sheets Comparison"),
    "relationships": ("العلاقات بين الشيتات", "Relationships"),
    "metrics": ("مقارنة المقاييس", "Metric Comparison"),
    "source": ("المصدر", "Source"),
    "generated": ("تاريخ الإنشاء", "Generated"),
    "filtered": ("السجلات المفلترة", "Filtered Rows"),
    "label": ("التصنيف", "Label"),
    "value": ("القيمة", "Value"),
    "share": ("النسبة %", "Share %"),
    "count": ("العدد", "Count"),
    "metric": ("المقياس", "Metric"),
    "notes": ("ملاحظات", "Notes"),
    "severity": ("الأهمية", "Severity"),
    "title": ("العنوان", "Title"),
    "detail": ("التفاصيل", "Detail"),
    "workbook": ("المصنف بالكامل", "Whole workbook"),
}

_SUMMARY_LABELS = {
    "sheet_count": ("عدد الشيتات", "Sheets"),
    "analyzed_sheets": ("الشيتات المحللة", "Analyzed sheets"),
    "total_rows": ("إجمالي السجلات", "Total rows"),
    "total_columns": ("إجمالي الأعمدة", "Total columns"),
    "total_cells": ("إجمالي الخلايا", "Total cells"),
    "avg_completeness_pct": ("متوسط الاكتمال %", "Avg completeness %"),
    "duplicate_rows_total": ("السجلات المكررة", "Duplicate rows"),
    "health_score": ("مؤشر الجودة (0-100)", "Health score (0-100)"),
}

_HEALTH_LABELS = {
    "completeness": ("الاكتمال", "Completeness"),
    "type_consistency": ("اتساق الأنواع", "Type consistency"),
    "uniqueness": ("عدم التكرار", "Uniqueness"),
    "key_integrity": ("سلامة المفاتيح", "Key integrity"),
    "header_quality": ("جودة العناوين", "Header quality"),
    "outlier_stability": ("استقرار القيم", "Outlier stability"),
}

_CROSS_CHART_TITLES = {
    "rows_by_sheet": ("عدد السجلات حسب الشيت", "Rows by sheet"),
    "completeness_by_sheet": ("نسبة الاكتمال حسب الشيت", "Completeness by sheet"),
    "primary_totals_by_sheet": ("إجمالي المقياس الرئيسي حسب الشيت", "Primary metric totals by sheet"),
    "health_radar": ("مكونات جودة البيانات", "Health components"),
}


def _t(key: str, lang: str) -> str:
    ar, en = _TXT[key]
    return ar if lang == "ar" else en


def _pick(obj: dict[str, Any], base: str, lang: str) -> str:
    """Pick `<base>_ar` / `<base>_en` (falling back to the other language / plain key)."""
    primary = obj.get(f"{base}_{lang}")
    other = obj.get(f"{base}_{'en' if lang == 'ar' else 'ar'}")
    return str(primary or other or obj.get(base) or "")


def _num(val: Any) -> Any:
    if isinstance(val, bool):
        return val
    n = _to_number(val)
    if n is None:
        return val if val is not None else ""
    return int(n) if float(n).is_integer() else round(n, 4)


# --- Save as sheet ---


def _default_name(scope: str, lang: str, sheet_name: Optional[str]) -> str:
    if scope == "cross_sheet":
        return "لوحة_تحليل_المصنف" if lang == "ar" else "Workbook_Dashboard"
    return f"لوحة_{sheet_name}" if lang == "ar" else f"Dashboard_{sheet_name}"


def _chart_rows(chart: dict[str, Any], lang: str) -> list[list[Any]]:
    """Flatten one chart payload into structured [section, widget, category, value, notes] rows."""
    section = f"{_t('chart', lang)}: {_pick(chart, 'title', lang)}"
    widget = f"{chart.get('type', '')} · {chart.get('agg', '')}".strip(" ·")
    rows: list[list[Any]] = []
    ctype = chart.get("type")
    if ctype == "scatter":
        for p in (chart.get("points") or [])[:MAX_TABLE_ROWS]:
            label = p.get("label") if p.get("label") not in (None, "") else f"x={p.get('x')}"
            rows.append([section, widget, str(label), _num(p.get("y")), f"x={p.get('x')}"])
        return rows
    if ctype == "histogram" and chart.get("bins"):
        for b in chart["bins"][:MAX_TABLE_ROWS]:
            share = b.get("share_pct")
            rows.append([section, widget, str(b.get("label", "")), _num(b.get("count")), f"{share}%" if share is not None else ""])
        return rows
    if ctype in ("stacked_bar", "grouped_bar") and chart.get("series") and chart.get("labels"):
        labels = chart["labels"]
        for s in chart["series"]:
            for i, lbl in enumerate(labels[:MAX_TABLE_ROWS]):
                vals = s.get("values") or []
                rows.append([section, widget, f"{lbl} · {s.get('name', '')}", _num(vals[i] if i < len(vals) else 0), ""])
        return rows
    for it in (chart.get("items") or [])[:MAX_TABLE_ROWS]:
        share = it.get("share_pct")
        rows.append([section, widget, str(it.get("label", "")), _num(it.get("value")), f"{share}%" if share is not None else ""])
    return rows


def _structured_rows_sheet(snapshot: dict[str, Any], lang: str, title: str) -> tuple[list[list[Any]], int]:
    rows: list[list[Any]] = []
    info = _t("info", lang)
    rows.append([info, _t("title", lang), title, "", ""])
    rows.append([info, _t("source", lang), snapshot.get("sheet", ""), "", ""])
    rows.append([info, _t("filtered", lang), "", _num(snapshot.get("filtered_rows", 0)),
                 f"{snapshot.get('filter_ratio_pct', 100)}% / {snapshot.get('total_rows', 0)}"])
    kpis = snapshot.get("kpis") or []
    for k in kpis:
        rows.append([_t("kpis", lang), _pick(k, "label", lang), _pick(k, "sub", lang), _num(k.get("value")), k.get("formatted", "")])
    charts = snapshot.get("charts") or []
    for ch in charts:
        rows.extend(_chart_rows(ch, lang))
    for ins in snapshot.get("insights") or []:
        rows.append([_t("insights", lang), _pick(ins, "title", lang), _pick(ins, "detail", lang), "", ins.get("severity", "")])
    widgets = (1 if kpis else 0) + len(charts)
    return rows, widgets


def _structured_rows_cross(snapshot: dict[str, Any], lang: str, title: str) -> tuple[list[list[Any]], int]:
    rows: list[list[Any]] = []
    info = _t("info", lang)
    rows.append([info, _t("title", lang), title, "", ""])
    rows.append([info, _t("source", lang), _t("workbook", lang), "", ""])
    summary = snapshot.get("workbook_summary") or {}
    for key, (ar, en) in _SUMMARY_LABELS.items():
        if key in summary:
            rows.append([_t("summary", lang), ar if lang == "ar" else en, "", _num(summary.get(key)), ""])
    for key, val in (summary.get("health_breakdown") or {}).items():
        ar, en = _HEALTH_LABELS.get(key, (key, key))
        rows.append([_t("health", lang), ar if lang == "ar" else en, key, _num(val), ""])
    for sc in snapshot.get("sheets_comparison") or []:
        notes = f"{sc.get('completeness_pct', '')}%"
        if sc.get("primary_metric_col"):
            notes += f" · {sc['primary_metric_col']}: {sc.get('primary_metric_sum')}"
        rows.append([_t("sheets", lang), sc.get("name", ""), f"{sc.get('col_count', 0)} cols", _num(sc.get("row_count", 0)), notes])
    for rel in snapshot.get("relationships") or []:
        rows.append([
            _t("relationships", lang),
            f"{rel.get('from_sheet')}.{rel.get('from_col')} → {rel.get('to_sheet')}.{rel.get('to_col')}",
            f"{rel.get('cardinality', '')} · orphans: {rel.get('orphan_count', 0)}",
            _num(rel.get("overlap_pct")),
            f"confidence {rel.get('confidence', '')}",
        ])
    for m in snapshot.get("metric_comparison") or []:
        rows.append([_t("metrics", lang), m.get("label", ""), m.get("agg", ""), _num(m.get("value")), f"{m.get('row_count', '')}"])
    for ins in snapshot.get("insights") or []:
        rows.append([_t("insights", lang), _pick(ins, "title", lang), _pick(ins, "detail", lang), "", ins.get("severity", "")])
    charts = snapshot.get("charts") or {}
    widgets = 1 + sum(1 for v in charts.values() if v)
    widgets += (1 if snapshot.get("relationships") else 0) + (1 if snapshot.get("metric_comparison") else 0)
    return rows, widgets


def save_dashboard_as_sheet(store: "WorkbookStore", req: dict[str, Any]) -> dict[str, Any]:
    from backend.cross_analytics import compute_cross_analytics
    from backend.smart_dashboard import compute_smart_dashboard

    scope = str(req.get("scope") or "sheet").lower()
    lang = "en" if str(req.get("lang") or "ar").lower().startswith("en") else "ar"
    if scope not in ("sheet", "cross_sheet"):
        raise ValueError("scope must be 'sheet' or 'cross_sheet'.")

    with store._lock:
        if not store.sheets:
            raise ValueError("No workbook loaded.")
        source_sheet = req.get("sheet_name")
        if scope == "sheet":
            if not source_sheet:
                raise ValueError("sheet_name is required for scope='sheet'.")
            store._get_sheet(source_sheet)  # KeyError if missing
            snapshot = compute_smart_dashboard(
                store,
                source_sheet,
                {
                    "search": req.get("search") or "",
                    "filters": req.get("filters") or [],
                    "filter_logic": req.get("filter_logic") or "and",
                    "slicers": req.get("slicers") or {},
                    "date_range": req.get("date_range"),
                    "numeric_range": req.get("numeric_range"),
                    "chart_specs": req.get("chart_specs") or [],
                    "lang": lang,
                },
            )
        else:
            snapshot = compute_cross_analytics(
                store,
                sheets=req.get("sheets") or None,
                metric_requests=req.get("metric_requests") or None,
                include_dashboards=False,
            )

        title = (req.get("title") or "").strip()
        if not title:
            if scope == "sheet":
                title = f"لوحة معلومات {source_sheet}" if lang == "ar" else f"{source_sheet} Dashboard"
            else:
                title = "لوحة تحليل المصنف" if lang == "ar" else "Workbook Analytics Dashboard"

        if scope == "sheet":
            data_rows, widgets = _structured_rows_sheet(snapshot, lang, title)
        else:
            data_rows, widgets = _structured_rows_cross(snapshot, lang, title)

        columns = list(COLUMNS_AR if lang == "ar" else COLUMNS_EN)
        rows = [
            {"_id": idx, "values": {columns[i]: (r[i] if i < len(r) else "") for i in range(len(columns))}}
            for idx, r in enumerate(data_rows, start=1)
        ]

        requested = (req.get("dashboard_sheet_name") or "").strip() or _default_name(scope, lang, source_sheet)
        existing = next((k for k in store.sheets if k.lower() == requested.lower()), None)
        replace = bool(req.get("replace_existing")) and existing is not None and store.sheets[existing].is_dashboard
        target_name = existing if replace else store._unique_sheet_name(requested)

        payload = {
            "scope": scope,
            "title": title,
            "lang": lang,
            "source_sheet": source_sheet if scope == "sheet" else None,
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "request": {k: v for k, v in req.items() if k not in ("dashboard_sheet_name", "replace_existing")},
            "snapshot": snapshot,
        }
        new_sheet = SheetData(
            name=target_name,
            columns=columns,
            rows=rows,
            next_id=len(rows) + 1,
            is_dashboard=True,
            dashboard_payload=payload,
        )
        if replace:
            old = store.sheets[target_name]
            old.push_undo()
            old.columns, old.rows, old.next_id = new_sheet.columns, new_sheet.rows, new_sheet.next_id
            old.column_formats = {}
            old.is_dashboard, old.dashboard_payload = True, payload
        else:
            store.sheets[target_name] = new_sheet
        store.dirty = True
        return {
            "dashboard_sheet_name": target_name,
            "row_count": len(rows),
            "widgets_count": widgets,
            "replaced": replace,
            "workbook": store.get_workbook_overview(),
        }


# --- XLSX rendering ---

_DARK = "1E293B"
_ACCENT = "0F766E"
_SECTION_FILL = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
_HEADER_FILL = PatternFill(start_color=_DARK, end_color=_DARK, fill_type="solid")
_BANNER_FILL = PatternFill(start_color=_ACCENT, end_color=_ACCENT, fill_type="solid")
_ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
_THIN = Side(style="thin", color="CBD5E1")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_SEVERITY_COLORS = {"critical": "B91C1C", "warning": "B45309", "positive": "047857", "info": "1D4ED8"}


class _Writer:
    def __init__(self, ws: "Worksheet", lang: str) -> None:
        self.ws = ws
        self.lang = lang
        self.row = 1
        self.charts = 0

    def cell(self, row: int, col: int, value: Any, **style: Any) -> Any:
        c = self.ws.cell(row=row, column=col)
        set_literal_cell_value(c, value)
        for k, v in style.items():
            setattr(c, k, v)
        return c

    def banner(self, title: str, subtitle: str) -> None:
        ws = self.ws
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
        self.cell(1, 1, title, font=Font(size=18, bold=True, color="FFFFFF"), fill=_BANNER_FILL,
                  alignment=Alignment(horizontal="center", vertical="center"))
        ws.row_dimensions[1].height = 36
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=12)
        self.cell(2, 1, subtitle, font=Font(size=10, italic=True, color="334155"),
                  alignment=Alignment(horizontal="center", vertical="center"))
        ws.row_dimensions[2].height = 20
        self.row = 4

    def section(self, title: str) -> None:
        ws = self.ws
        ws.merge_cells(start_row=self.row, start_column=1, end_row=self.row, end_column=12)
        self.cell(self.row, 1, title, font=Font(size=13, bold=True, color=_DARK), fill=_SECTION_FILL,
                  alignment=Alignment(vertical="center"))
        ws.row_dimensions[self.row].height = 22
        self.row += 1

    def table(self, headers: list[str], rows: list[list[Any]], num_fmt: str = "#,##0.##") -> tuple[int, int]:
        """Write a header + rows table at the cursor; returns (header_row, last_row)."""
        header_row = self.row
        for ci, h in enumerate(headers, start=1):
            self.cell(header_row, ci, h, font=Font(bold=True, color="FFFFFF"), fill=_HEADER_FILL,
                      alignment=Alignment(horizontal="center", vertical="center"), border=_BORDER)
        for ri, r in enumerate(rows, start=1):
            for ci, v in enumerate(r, start=1):
                c = self.cell(header_row + ri, ci, v, border=_BORDER)
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    c.number_format = num_fmt
                    c.alignment = Alignment(horizontal="right")
                if ri % 2 == 0:
                    c.fill = _ZEBRA_FILL
        last = header_row + max(len(rows), 0)
        self.row = last + 2
        return header_row, last

    def chart_block(self, kind: str, title: str, headers: list[str], rows: list[list[Any]],
                    x_label: str = "", y_label: str = "") -> None:
        """Write a chart's source table and embed a native chart next to it."""
        start = self.row
        if not rows:
            self.cell(start, 1, "—", font=Font(italic=True, color="64748B"))
            self.row = start + 2
            return
        header_row, last = self.table(headers, rows)
        chart = _build_chart(self.ws, kind, title, header_row, last, len(headers), x_label, y_label)
        if chart is not None:
            anchor_col = get_column_letter(len(headers) + 2)
            self.ws.add_chart(chart, f"{anchor_col}{start}")
            self.charts += 1
            self.row = max(self.row, start + CHART_ROW_SPAN)


def _build_chart(ws: "Worksheet", kind: str, title: str, header_row: int, last_row: int, ncols: int,
                 x_label: str, y_label: str) -> Any:
    if last_row <= header_row:
        return None
    cats = Reference(ws, min_col=1, min_row=header_row + 1, max_row=last_row)
    if kind == "scatter":
        chart = ScatterChart()
        chart.style = 13
        xs = Reference(ws, min_col=1, min_row=header_row + 1, max_row=last_row)
        ys = Reference(ws, min_col=2, min_row=header_row, max_row=last_row)
        series = Series(ys, xs, title_from_data=True)
        series.marker.symbol = "circle"
        series.marker.size = 6
        series.graphicalProperties.line.noFill = True
        chart.series.append(series)
        chart.x_axis.title = x_label or None
        chart.y_axis.title = y_label or None
    else:
        if kind in ("pie",):
            chart = PieChart()
        elif kind == "donut":
            chart = DoughnutChart()
            chart.holeSize = 55
        elif kind == "line":
            chart = LineChart()
        elif kind == "area":
            chart = AreaChart()
        elif kind == "radar":
            chart = RadarChart()
            chart.type = "marker"
        else:
            chart = BarChart()
            chart.type = "bar" if kind in ("hbar", "funnel") else "col"
            if kind == "stacked_bar":
                chart.grouping = "stacked"
                chart.overlap = 100
            elif kind == "histogram":
                chart.gapWidth = 5
        max_col = ncols if kind in ("stacked_bar", "grouped_bar") else 2
        data = Reference(ws, min_col=2, max_col=max(2, max_col), min_row=header_row, max_row=last_row)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        if kind not in ("pie", "donut", "radar") and hasattr(chart, "y_axis"):
            if y_label:
                chart.y_axis.title = y_label
            if x_label:
                chart.x_axis.title = x_label
        if kind not in ("stacked_bar", "grouped_bar", "pie", "donut") and hasattr(chart, "legend"):
            chart.legend = None
    chart.title = (title or "")[:120] or None
    chart.width = 17
    chart.height = 8
    return chart


def _sheet_chart_table(ch: dict[str, Any], lang: str) -> tuple[str, list[str], list[list[Any]]]:
    ctype = ch.get("type") or "bar"
    label_h = ch.get("x_col") or _t("label", lang)
    value_h = ch.get("y_col") or _t("count", lang)
    if ctype == "scatter":
        pts = (ch.get("points") or [])[:500]
        headers = [ch.get("x_label") or ch.get("x_col") or "X", ch.get("y_label") or ch.get("y_col") or "Y", _t("label", lang)]
        return "scatter", headers, [[_num(p.get("x")), _num(p.get("y")), str(p.get("label") or "")] for p in pts]
    if ctype == "histogram" and ch.get("bins"):
        rows = [[str(b.get("label", "")), _num(b.get("count")), _num(b.get("share_pct"))] for b in ch["bins"][:MAX_TABLE_ROWS]]
        return "histogram", [value_h, _t("count", lang), _t("share", lang)], rows
    if ctype in ("stacked_bar", "grouped_bar") and ch.get("series") and ch.get("labels"):
        labels = ch["labels"][:MAX_TABLE_ROWS]
        series = ch["series"][:12]
        headers = [label_h] + [str(s.get("name", "")) or f"S{i + 1}" for i, s in enumerate(series)]
        rows = []
        for i, lbl in enumerate(labels):
            row: list[Any] = [str(lbl)]
            for s in series:
                vals = s.get("values") or []
                row.append(_num(vals[i] if i < len(vals) else 0))
            rows.append(row)
        return ctype, headers, rows
    items = (ch.get("items") or [])[:MAX_TABLE_ROWS]
    rows = [[str(it.get("label", "")), _num(it.get("value")), _num(it.get("share_pct")) if it.get("share_pct") is not None else ""]
            for it in items]
    kind = ctype if ctype in ("bar", "hbar", "line", "area", "pie", "donut", "funnel", "radar") else "bar"
    return kind, [label_h, value_h, _t("share", lang)], rows


def _write_insights(w: _Writer, insights: list[dict[str, Any]], lang: str) -> None:
    if not insights:
        return
    w.section(_t("insights", lang))
    header_row = w.row
    for ci, h in enumerate([_t("severity", lang), _t("title", lang), _t("detail", lang)], start=1):
        w.cell(header_row, ci, h, font=Font(bold=True, color="FFFFFF"), fill=_HEADER_FILL, border=_BORDER)
    for i, ins in enumerate(insights, start=1):
        sev = str(ins.get("severity", "info"))
        w.cell(header_row + i, 1, sev, font=Font(bold=True, color=_SEVERITY_COLORS.get(sev, "1D4ED8")), border=_BORDER)
        w.cell(header_row + i, 2, _pick(ins, "title", lang), border=_BORDER, alignment=Alignment(wrap_text=True, vertical="top"))
        w.cell(header_row + i, 3, _pick(ins, "detail", lang), border=_BORDER, alignment=Alignment(wrap_text=True, vertical="top"))
    w.row = header_row + len(insights) + 2


def write_dashboard_worksheet(ws: "Worksheet", sheet: SheetData) -> None:
    payload = sheet.dashboard_payload or {}
    snapshot = payload.get("snapshot") or {}
    lang = payload.get("lang") or "ar"
    scope = payload.get("scope") or "sheet"
    if lang == "ar":
        ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False

    w = _Writer(ws, lang)
    source = payload.get("source_sheet") or _t("workbook", lang)
    subtitle = f"{_t('source', lang)}: {source}  ·  {_t('generated', lang)}: {payload.get('generated_at', '')}"
    if scope == "sheet":
        subtitle += f"  ·  {_t('filtered', lang)}: {snapshot.get('filtered_rows', 0)} / {snapshot.get('total_rows', 0)}"
    w.banner(str(payload.get("title") or sheet.name), subtitle)

    if scope == "cross_sheet":
        _write_cross_dashboard(w, snapshot, lang)
    else:
        _write_sheet_dashboard(w, snapshot, lang)

    widths = {1: 34, 2: 18, 3: 16, 4: 16, 5: 14}
    for col in range(1, 26):
        ws.column_dimensions[get_column_letter(col)].width = widths.get(col, 13)


def _write_sheet_dashboard(w: _Writer, snapshot: dict[str, Any], lang: str) -> None:
    kpis = snapshot.get("kpis") or []
    if kpis:
        w.section(_t("kpis", lang))
        w.table(
            [_t("metric", lang), _t("value", lang), _t("notes", lang), "Display"],
            [[_pick(k, "label", lang), _num(k.get("value")), _pick(k, "sub", lang), str(k.get("formatted", ""))] for k in kpis],
        )
    for ch in snapshot.get("charts") or []:
        title = _pick(ch, "title", lang)
        w.section(f"{_t('chart', lang)}: {title}")
        kind, headers, rows = _sheet_chart_table(ch, lang)
        w.chart_block(kind, title, headers, rows, x_label=str(ch.get("x_label") or ""), y_label=str(ch.get("y_label") or ""))
    _write_insights(w, snapshot.get("insights") or [], lang)


def _write_cross_dashboard(w: _Writer, snapshot: dict[str, Any], lang: str) -> None:
    summary = snapshot.get("workbook_summary") or {}
    w.section(_t("summary", lang))
    w.table(
        [_t("metric", lang), _t("value", lang)],
        [[(ar if lang == "ar" else en), _num(summary.get(k))] for k, (ar, en) in _SUMMARY_LABELS.items() if k in summary],
    )

    charts = snapshot.get("charts") or {}
    for key, kind in (("health_radar", "radar"), ("rows_by_sheet", "bar"), ("completeness_by_sheet", "hbar"),
                      ("primary_totals_by_sheet", "bar")):
        data = charts.get(key) or []
        if not data:
            continue
        ar, en = _CROSS_CHART_TITLES[key]
        title = ar if lang == "ar" else en
        w.section(f"{_t('chart', lang)}: {title}")
        rows = [[(_pick(d, "label", lang) if key == "health_radar" else str(d.get("label", ""))), _num(d.get("value"))]
                for d in data[:MAX_TABLE_ROWS]]
        w.chart_block(kind, title, [_t("label", lang), _t("value", lang)], rows)

    comp = snapshot.get("sheets_comparison") or []
    if comp:
        w.section(_t("sheets", lang))
        hdr = (["الشيت", "السجلات", "الأعمدة", "الاكتمال %", "المكررات", "المقياس الرئيسي", "الإجمالي", "المتوسط"]
               if lang == "ar" else
               ["Sheet", "Rows", "Columns", "Completeness %", "Duplicates", "Primary metric", "Sum", "Average"])
        w.table(hdr, [[s.get("name", ""), _num(s.get("row_count")), _num(s.get("col_count")), _num(s.get("completeness_pct")),
                       _num(s.get("duplicate_rows")), s.get("primary_metric_col") or "—",
                       _num(s.get("primary_metric_sum")) if s.get("primary_metric_sum") is not None else "",
                       _num(s.get("primary_metric_avg")) if s.get("primary_metric_avg") is not None else ""] for s in comp])

    rels = snapshot.get("relationships") or []
    if rels:
        w.section(_t("relationships", lang))
        hdr = (["من شيت", "العمود", "إلى شيت", "العمود", "التطابق %", "النوع", "المفقود", "الثقة"]
               if lang == "ar" else
               ["From sheet", "Column", "To sheet", "Column", "Overlap %", "Cardinality", "Orphans", "Confidence"])
        w.table(hdr, [[r.get("from_sheet", ""), r.get("from_col", ""), r.get("to_sheet", ""), r.get("to_col", ""),
                       _num(r.get("overlap_pct")), r.get("cardinality", ""), _num(r.get("orphan_count")),
                       _num(r.get("confidence"))] for r in rels[:MAX_TABLE_ROWS]])

    metrics = snapshot.get("metric_comparison") or []
    if metrics:
        title = _t("metrics", lang)
        w.section(title)
        w.chart_block("bar", title, [_t("metric", lang), _t("value", lang)],
                      [[m.get("label", ""), _num(m.get("value"))] for m in metrics[:MAX_TABLE_ROWS]])

    _write_insights(w, snapshot.get("insights") or [], lang)
