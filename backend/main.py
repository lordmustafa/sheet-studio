"""FastAPI server exposing all SheetStudio workbook, sheet, analytics, pivot, cleaning,
export, and Microsoft Graph authentication APIs, plus the static frontend SPA.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any, Optional
from urllib.parse import quote

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from backend.cross_analytics import compute_cross_analytics
from backend.dashboard_export import save_dashboard_as_sheet
from backend.excel_fetcher import ExcelFetchError, fetch_excel_from_url
from backend.ms_graph import MicrosoftGraphManager
from backend.sample_workbook import generate_sample_workbook_bytes
from backend.smart_dashboard import compute_smart_dashboard
from backend.templates_catalog import generate_template_xlsx_bytes, get_templates_list
from backend.workbook_store import WorkbookStore

if getattr(sys, "frozen", False):
    ROOT_DIR = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
    FRONTEND_DIR = ROOT_DIR / "frontend"
    DATA_DIR = Path.home() / ".sheetstudio" / "data"
else:
    ROOT_DIR = Path(__file__).resolve().parent.parent
    FRONTEND_DIR = ROOT_DIR / "frontend"
    DATA_DIR = ROOT_DIR / "data"

DATA_DIR.mkdir(parents=True, exist_ok=True)

MAX_UPLOAD_BYTES = 50 * 1024 * 1024  # 50 MB

# Only the local app / Office add-in (localhost, 127.0.0.1 on any port) and GitHub Pages
# deployments (https://<user>.github.io) may call this API from a browser. No cookies are used,
# so credentials are disabled (a wildcard origin + credentials would let any site drive the API).
ALLOWED_ORIGIN_REGEX = r"^(https?://(localhost|127\.0\.0\.1)(:\d+)?|https://[A-Za-z0-9-]+\.github\.io|https://sheet-studio\.m0stafa\.dev)$"

app = FastAPI(title="SheetStudio API", version="2.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origin_regex=ALLOWED_ORIGIN_REGEX,
    allow_credentials=False,
    allow_methods=["GET", "POST", "PUT", "PATCH", "DELETE", "OPTIONS"],
    allow_headers=["*"],
)

store = WorkbookStore(DATA_DIR)
graph_manager = MicrosoftGraphManager()


# --- Pydantic Request Schemas ---


class LoadUrlRequest(BaseModel):
    url: str


class LoadTemplateRequest(BaseModel):
    template_id: str
    lang: str = "ar"


class QuerySheetRequest(BaseModel):
    search: str = ""
    filters: list[dict[str, Any]] = Field(default_factory=list)
    filter_logic: str = "and"
    sort_by: Optional[str] = None
    sort_dir: str = "asc"
    page: int = 1
    page_size: int = 50


class RowValuesRequest(BaseModel):
    values: dict[str, Any] = Field(default_factory=dict)


class BulkPasteRequest(BaseModel):
    rows: list[dict[str, Any]] = Field(default_factory=list)
    new_columns: list[str] = Field(default_factory=list)
    replace_existing: bool = False


class PatchCellRequest(BaseModel):
    column: str
    value: Any = ""


class DeleteRowsRequest(BaseModel):
    row_ids: list[int]


class AddColumnRequest(BaseModel):
    name: str
    default_value: Any = ""
    formula: Optional[str] = None


class RenameColumnRequest(BaseModel):
    old_name: str
    new_name: str


class DeleteColumnRequest(BaseModel):
    name: str


class ColumnFormatItem(BaseModel):
    column: str
    format: dict[str, Any]
    convert_values: bool = True
    on_error: str = "keep"
    default_value: Any = ""


class ColumnFormatRequest(BaseModel):
    column: Optional[str] = None
    format: Optional[dict[str, Any]] = None
    convert_values: bool = True
    on_error: str = "keep"
    default_value: Any = ""
    lang: str = "en"
    columns: Optional[list[ColumnFormatItem]] = None


class CrossAnalyticsRequest(BaseModel):
    sheets: list[str] = Field(default_factory=list)
    metric_requests: list[dict[str, Any]] = Field(default_factory=list)
    include_dashboards: bool = False


class SmartDashboardRequest(BaseModel):
    search: str = ""
    filters: list[dict[str, Any]] = Field(default_factory=list)
    filter_logic: str = "and"
    slicers: dict[str, list[Any]] = Field(default_factory=dict)
    date_range: Optional[dict[str, Any]] = None
    numeric_range: Optional[dict[str, Any]] = None
    chart_specs: list[dict[str, Any]] = Field(default_factory=list)
    lang: str = "ar"


class SaveDashboardRequest(BaseModel):
    scope: str = "sheet"
    sheet_name: Optional[str] = None
    dashboard_sheet_name: Optional[str] = None
    title: Optional[str] = None
    lang: str = "ar"
    replace_existing: bool = False
    search: str = ""
    filters: list[dict[str, Any]] = Field(default_factory=list)
    filter_logic: str = "and"
    slicers: dict[str, list[Any]] = Field(default_factory=dict)
    date_range: Optional[dict[str, Any]] = None
    numeric_range: Optional[dict[str, Any]] = None
    chart_specs: list[dict[str, Any]] = Field(default_factory=list)
    metric_requests: list[dict[str, Any]] = Field(default_factory=list)
    sheets: list[str] = Field(default_factory=list)


class CreateSheetRequest(BaseModel):
    name: str
    columns: list[str] = Field(default_factory=list)


class RenameSheetRequest(BaseModel):
    new_name: str


class DuplicateSheetRequest(BaseModel):
    new_name: Optional[str] = None


class FindReplaceRequest(BaseModel):
    find_text: str
    replace_text: str = ""
    column: Optional[str] = None
    match_case: bool = False


class RemoveDuplicatesRequest(BaseModel):
    columns: Optional[list[str]] = None


class FillEmptyRequest(BaseModel):
    column: str
    fill_value: Any = ""


class PivotRequest(BaseModel):
    group_by: str
    value_col: Optional[str] = None
    agg: str = "count"
    limit: int = 25


class SmartLookupRequest(BaseModel):
    source_key: str
    target_sheet: str
    target_key: str
    pull_columns: list[str]
    not_found_value: Any = ""
    mode: str = "new_sheet"
    new_sheet_name: Optional[str] = None
    match_strategy: str = "first"


class FilterToSheetRequest(BaseModel):
    search: str = ""
    filters: list[dict[str, Any]] = Field(default_factory=list)
    filter_logic: str = "and"
    columns: Optional[list[str]] = None
    sort_by: Optional[str] = None
    sort_dir: str = "asc"
    new_sheet_name: Optional[str] = None


class CompareSheetsRequest(BaseModel):
    sheet_a: str
    key_a: str
    sheet_b: str
    key_b: str
    val_a: Optional[str] = None
    val_b: Optional[str] = None
    only_differences: bool = False
    new_sheet_name: Optional[str] = None
    tolerance: float = 0.0


class ConditionalRollupRequest(BaseModel):
    source_key: str
    detail_sheet: str
    detail_key: str
    agg: str = "sum"
    value_col: Optional[str] = None
    condition_col: Optional[str] = None
    condition_op: str = "equals"
    condition_val: Any = ""
    result_col_name: Optional[str] = None
    mode: str = "in_place"
    new_sheet_name: Optional[str] = None


class TransformColumnsRequest(BaseModel):
    action: str
    column: Optional[str] = None
    delimiter: str = " "
    columns: Optional[list[str]] = None
    separator: str = " - "
    new_column_name: Optional[str] = None


class AppendSheetsRequest(BaseModel):
    sheet_names: list[str]
    include_source_col: bool = True
    source_col_name: Optional[str] = None
    align_mode: str = "union"
    new_sheet_name: Optional[str] = None


class SplitSheetRequest(BaseModel):
    group_col: str
    max_sheets: int = 20
    prefix: Optional[str] = None
    include_empty: bool = False


class ConditionalRulesRequest(BaseModel):
    result_col_name: str = ""
    rules: list[dict[str, Any]] = Field(default_factory=list)
    default_value: Any = ""
    mode: str = "in_place"
    new_sheet_name: Optional[str] = None


class GraphTokenRequest(BaseModel):
    access_token: str


class GraphDeviceCodeRequest(BaseModel):
    client_id: str
    tenant_id: str = "common"


class DeleteHistoryRequest(BaseModel):
    url: str


# --- Helpers ---


def _content_disposition(filename: str) -> str:
    safe_ascii = "".join(c if 32 <= ord(c) < 127 and c not in '"\\' else "_" for c in filename)
    encoded = quote(filename, safe="")
    return f"attachment; filename=\"{safe_ascii}\"; filename*=UTF-8''{encoded}"


# --- Workbook Loading & Meta Endpoints ---


@app.get("/api/health")
async def health() -> dict[str, Any]:
    return {"status": "ok", "app": "SheetStudio"}


@app.get("/api/workbook")
async def get_workbook() -> dict[str, Any]:
    return store.get_workbook_overview()


@app.post("/api/workbook/load-url")
async def load_from_url(req: LoadUrlRequest) -> dict[str, Any]:
    token = graph_manager.state.access_token
    try:
        fetched = await fetch_excel_from_url(req.url, access_token=token)
        overview = store.load_workbook(
            data=fetched.content,
            file_format=fetched.file_format,
            filename=fetched.filename,
            source_url=fetched.source_url,
            provider=fetched.provider,
            graph_drive_id=fetched.graph_drive_id,
            graph_item_id=fetched.graph_item_id,
        )
        return overview
    except ExcelFetchError as exc:
        raise HTTPException(
            status_code=exc.status_code,
            detail={
                "code": exc.code,
                "message": exc.message,
                "hint_ar": exc.hint_ar,
                "hint_en": exc.hint_en,
            },
        )
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail={
                "code": "PARSE_ERROR",
                "message": str(exc),
                "hint_ar": f"تعذر قراءة بنية ملف الإكسل: {exc}",
                "hint_en": f"Failed to parse Excel workbook: {exc}",
            },
        )


@app.post("/api/workbook/refresh")
async def refresh_workbook() -> dict[str, Any]:
    if not store.source_url:
        raise HTTPException(status_code=400, detail="Current workbook was not loaded from a link.")
    return await load_from_url(LoadUrlRequest(url=store.source_url))


def _too_large_exception() -> HTTPException:
    mb = MAX_UPLOAD_BYTES // (1024 * 1024)
    return HTTPException(
        status_code=413,
        detail={
            "code": "FILE_TOO_LARGE",
            "message": f"File exceeds the {mb} MB upload limit.",
            "hint_ar": f"حجم الملف يتجاوز الحد الأقصى المسموح ({mb} ميغابايت).",
            "hint_en": f"The file is larger than the maximum allowed size ({mb} MB).",
        },
    )


@app.post("/api/workbook/upload")
async def upload_workbook(file: UploadFile = File(...)) -> dict[str, Any]:
    if file.size is not None and file.size > MAX_UPLOAD_BYTES:
        raise _too_large_exception()
    data = await file.read(MAX_UPLOAD_BYTES + 1)
    if len(data) > MAX_UPLOAD_BYTES:
        raise _too_large_exception()
    filename = file.filename or "uploaded.xlsx"
    suffix = Path(filename).suffix.lower().lstrip(".")
    if suffix not in ("xlsx", "xlsm", "xltx", "xls", "csv"):
        raise HTTPException(
            status_code=400,
            detail={
                "code": "INVALID_FORMAT",
                "message": "Unsupported file type.",
                "hint_ar": "يرجى رفع ملف إكسل بصيغة .xlsx أو .xlsm أو .xls أو .csv.",
                "hint_en": "Please upload a valid .xlsx, .xlsm, .xls, or .csv file.",
            },
        )
    try:
        return store.load_workbook(
            data=data,
            file_format=suffix,
            filename=filename,
            source_url=None,
            provider="upload",
        )
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail={
                "code": "PARSE_ERROR",
                "message": str(exc),
                "hint_ar": f"تعذر قراءة الملف: {exc}",
                "hint_en": f"Failed to parse file: {exc}",
            },
        )


@app.post("/api/workbook/load-demo")
async def load_demo_workbook() -> dict[str, Any]:
    data = generate_sample_workbook_bytes()
    return store.load_workbook(
        data=data,
        file_format="xlsx",
        filename="منظومة_الأعمال_المتكاملة_7_شيتات.xlsx",
        source_url=None,
        provider="demo",
    )


@app.get("/api/templates")
async def list_templates(lang: str = "ar") -> dict[str, Any]:
    return {"items": get_templates_list(lang)}


@app.post("/api/workbook/load-template")
async def load_template_workbook(req: LoadTemplateRequest) -> dict[str, Any]:
    try:
        data, filename = generate_template_xlsx_bytes(req.template_id, req.lang)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    return store.load_workbook(
        data=data,
        file_format="xlsx",
        filename=filename,
        source_url=None,
        provider="template",
    )


@app.get("/api/history")
async def get_history() -> dict[str, Any]:
    return {"items": store.get_recent_links()}


@app.post("/api/history/delete")
async def delete_history(req: DeleteHistoryRequest) -> dict[str, Any]:
    return {"items": store.delete_recent_link(req.url)}


# --- Sheet Management Endpoints ---


@app.post("/api/sheets")
async def create_sheet(req: CreateSheetRequest) -> dict[str, Any]:
    try:
        return store.create_sheet(req.name, req.columns)
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheets/{sheet_name}/rename")
async def rename_sheet(sheet_name: str, req: RenameSheetRequest) -> dict[str, Any]:
    try:
        return store.rename_sheet(sheet_name, req.new_name)
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheets/{sheet_name}/duplicate")
async def duplicate_sheet(sheet_name: str, req: DuplicateSheetRequest) -> dict[str, Any]:
    try:
        return store.duplicate_sheet(sheet_name, req.new_name)
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.delete("/api/sheets/{sheet_name}")
async def delete_sheet(sheet_name: str) -> dict[str, Any]:
    try:
        return store.delete_sheet(sheet_name)
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# --- Sheet Data Query & CRUD Endpoints ---


@app.post("/api/sheet/{sheet_name}/query")
async def query_sheet(sheet_name: str, req: QuerySheetRequest) -> dict[str, Any]:
    try:
        return store.query_sheet(
            sheet_name=sheet_name,
            search=req.search,
            filters=req.filters,
            filter_logic=req.filter_logic,
            sort_by=req.sort_by,
            sort_dir=req.sort_dir,
            page=req.page,
            page_size=req.page_size,
        )
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/rows")
async def add_row(sheet_name: str, req: RowValuesRequest) -> dict[str, Any]:
    try:
        return {"row": store.add_row(sheet_name, req.values), "workbook": store.get_workbook_overview()}
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/paste")
async def paste_rows(sheet_name: str, req: BulkPasteRequest) -> dict[str, Any]:
    try:
        return store.bulk_paste_rows(
            sheet_name=sheet_name,
            rows=req.rows,
            new_columns=req.new_columns,
            replace_existing=req.replace_existing,
        )
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/rows/delete")
async def delete_rows(sheet_name: str, req: DeleteRowsRequest) -> dict[str, Any]:
    try:
        deleted = store.delete_rows(sheet_name, req.row_ids)
        return {"deleted": deleted, "workbook": store.get_workbook_overview()}
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.put("/api/sheet/{sheet_name}/rows/{row_id}")
async def update_row(sheet_name: str, row_id: int, req: RowValuesRequest) -> dict[str, Any]:
    try:
        return {"row": store.update_row(sheet_name, row_id, req.values)}
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.patch("/api/sheet/{sheet_name}/rows/{row_id}/cell")
async def patch_cell(sheet_name: str, row_id: int, req: PatchCellRequest) -> dict[str, Any]:
    try:
        return {"row": store.patch_cell(sheet_name, row_id, req.column, req.value)}
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/rows/{row_id}/duplicate")
async def duplicate_row(sheet_name: str, row_id: int) -> dict[str, Any]:
    try:
        return {"row": store.duplicate_row(sheet_name, row_id), "workbook": store.get_workbook_overview()}
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


# --- Column Operations ---


@app.post("/api/sheet/{sheet_name}/columns")
async def add_column(sheet_name: str, req: AddColumnRequest) -> dict[str, Any]:
    try:
        meta = store.add_column(sheet_name, req.name, req.default_value, req.formula)
        return {"sheet": meta, "workbook": store.get_workbook_overview()}
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/columns/rename")
async def rename_column(sheet_name: str, req: RenameColumnRequest) -> dict[str, Any]:
    try:
        meta = store.rename_column(sheet_name, req.old_name, req.new_name)
        return {"sheet": meta, "workbook": store.get_workbook_overview()}
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/columns/delete")
async def delete_column(sheet_name: str, req: DeleteColumnRequest) -> dict[str, Any]:
    try:
        meta = store.delete_column(sheet_name, req.name)
        return {"sheet": meta, "workbook": store.get_workbook_overview()}
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


def _format_items(req: ColumnFormatRequest) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    if req.column and req.format is not None:
        items.append(
            {
                "column": req.column,
                "format": req.format,
                "convert_values": req.convert_values,
                "on_error": req.on_error,
                "default_value": req.default_value,
            }
        )
    for it in req.columns or []:
        items.append(it.model_dump())
    return items


@app.post("/api/sheet/{sheet_name}/columns/format/preview")
async def preview_column_format(sheet_name: str, req: ColumnFormatRequest) -> dict[str, Any]:
    items = _format_items(req)
    if not items:
        raise HTTPException(status_code=400, detail="Provide 'column' and 'format'.")
    try:
        first = items[0]
        result = store.preview_column_format(
            sheet_name,
            first["column"],
            first["format"],
            first["convert_values"],
            first["on_error"],
            first["default_value"],
            req.lang,
        )
        if len(items) > 1:
            result["previews"] = [result] + [
                store.preview_column_format(
                    sheet_name, it["column"], it["format"], it["convert_values"], it["on_error"], it["default_value"], req.lang
                )
                for it in items[1:]
            ]
        return result
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc).strip("'\""))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/columns/format")
async def apply_column_format(sheet_name: str, req: ColumnFormatRequest) -> dict[str, Any]:
    items = _format_items(req)
    if not items:
        raise HTTPException(status_code=400, detail="Provide 'column' and 'format' (or a 'columns' list).")
    try:
        return store.apply_column_formats(sheet_name, items)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc).strip("'\""))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# --- Cleaning, Undo/Redo, Analytics, Pivot ---


@app.post("/api/sheet/{sheet_name}/tools/find-replace")
async def find_replace(sheet_name: str, req: FindReplaceRequest) -> dict[str, Any]:
    try:
        return store.find_replace(sheet_name, req.find_text, req.replace_text, req.column, req.match_case)
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/tools/remove-duplicates")
async def remove_duplicates(sheet_name: str, req: RemoveDuplicatesRequest) -> dict[str, Any]:
    try:
        res = store.remove_duplicates(sheet_name, req.columns)
        res["workbook"] = store.get_workbook_overview()
        return res
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/tools/trim")
async def trim_whitespace(sheet_name: str) -> dict[str, Any]:
    try:
        return store.trim_whitespace(sheet_name)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/tools/fill-empty")
async def fill_empty(sheet_name: str, req: FillEmptyRequest) -> dict[str, Any]:
    try:
        return store.fill_empty(sheet_name, req.column, req.fill_value)
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/undo")
async def undo_sheet(sheet_name: str) -> dict[str, Any]:
    try:
        res = store.undo(sheet_name)
        res["workbook"] = store.get_workbook_overview()
        return res
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/redo")
async def redo_sheet(sheet_name: str) -> dict[str, Any]:
    try:
        res = store.redo(sheet_name)
        res["workbook"] = store.get_workbook_overview()
        return res
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.get("/api/sheet/{sheet_name}/analytics")
async def sheet_analytics(sheet_name: str) -> dict[str, Any]:
    try:
        return store.get_sheet_analytics(sheet_name)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/pivot")
async def sheet_pivot(sheet_name: str, req: PivotRequest) -> dict[str, Any]:
    try:
        return store.compute_pivot(sheet_name, req.group_by, req.value_col, req.agg, req.limit)
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# --- Cross-Sheet Analytics, Smart Dashboards & Dashboard Sheets ---


@app.get("/api/workbook/cross-analytics")
async def cross_analytics_get(include_dashboards: bool = False) -> dict[str, Any]:
    return compute_cross_analytics(store, include_dashboards=include_dashboards)


@app.post("/api/workbook/cross-analytics")
async def cross_analytics_post(req: Optional[CrossAnalyticsRequest] = None) -> dict[str, Any]:
    req = req or CrossAnalyticsRequest()
    try:
        return compute_cross_analytics(
            store,
            sheets=req.sheets or None,
            metric_requests=req.metric_requests or None,
            include_dashboards=req.include_dashboards,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/smart-dashboard")
async def smart_dashboard(sheet_name: str, req: Optional[SmartDashboardRequest] = None) -> dict[str, Any]:
    req = req or SmartDashboardRequest()
    try:
        return compute_smart_dashboard(store, sheet_name, req.model_dump())
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc).strip("'\""))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/dashboards/save-as-sheet")
async def save_dashboard_as_sheet_endpoint(req: SaveDashboardRequest) -> dict[str, Any]:
    try:
        return save_dashboard_as_sheet(store, req.model_dump())
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc).strip("'\""))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# --- Smart Cross-Sheet Operations ---


@app.post("/api/sheet/{sheet_name}/smart/lookup")
async def smart_lookup(sheet_name: str, req: SmartLookupRequest) -> dict[str, Any]:
    try:
        return store.smart_lookup(
            source_sheet=sheet_name,
            source_key=req.source_key,
            target_sheet=req.target_sheet,
            target_key=req.target_key,
            pull_columns=req.pull_columns,
            not_found_value=req.not_found_value,
            mode=req.mode,
            new_sheet_name=req.new_sheet_name,
            match_strategy=req.match_strategy,
        )
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/smart/filter-to-sheet")
async def filter_to_sheet(sheet_name: str, req: FilterToSheetRequest) -> dict[str, Any]:
    try:
        return store.extract_filtered_sheet(
            source_sheet=sheet_name,
            search=req.search,
            filters=req.filters,
            filter_logic=req.filter_logic,
            columns=req.columns,
            sort_by=req.sort_by,
            sort_dir=req.sort_dir,
            new_sheet_name=req.new_sheet_name,
        )
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/smart/compare-sheets")
async def compare_sheets(req: CompareSheetsRequest) -> dict[str, Any]:
    try:
        return store.compare_sheets(
            sheet_a=req.sheet_a,
            key_a=req.key_a,
            sheet_b=req.sheet_b,
            key_b=req.key_b,
            val_a=req.val_a,
            val_b=req.val_b,
            only_differences=req.only_differences,
            new_sheet_name=req.new_sheet_name,
            tolerance=req.tolerance,
        )
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/smart/append-sheets")
async def append_sheets(req: AppendSheetsRequest) -> dict[str, Any]:
    try:
        return store.append_sheets(
            sheet_names=req.sheet_names,
            include_source_col=req.include_source_col,
            source_col_name=req.source_col_name,
            align_mode=req.align_mode,
            new_sheet_name=req.new_sheet_name,
        )
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/smart/rollup")
async def conditional_rollup(sheet_name: str, req: ConditionalRollupRequest) -> dict[str, Any]:
    try:
        return store.conditional_rollup(
            source_sheet=sheet_name,
            source_key=req.source_key,
            detail_sheet=req.detail_sheet,
            detail_key=req.detail_key,
            agg=req.agg,
            value_col=req.value_col,
            condition_col=req.condition_col,
            condition_op=req.condition_op,
            condition_val=req.condition_val,
            result_col_name=req.result_col_name,
            mode=req.mode,
            new_sheet_name=req.new_sheet_name,
        )
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/smart/transform")
async def transform_columns(sheet_name: str, req: TransformColumnsRequest) -> dict[str, Any]:
    try:
        return store.transform_columns(
            sheet_name=sheet_name,
            action=req.action,
            column=req.column,
            delimiter=req.delimiter,
            columns=req.columns,
            separator=req.separator,
            new_column_name=req.new_column_name,
        )
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/smart/split-sheet")
async def split_sheet(sheet_name: str, req: SplitSheetRequest) -> dict[str, Any]:
    try:
        return store.split_sheet_by_column(
            sheet_name=sheet_name,
            group_col=req.group_col,
            max_sheets=req.max_sheets,
            prefix=req.prefix,
            include_empty=req.include_empty,
        )
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/sheet/{sheet_name}/smart/conditional-rules")
async def conditional_rules(sheet_name: str, req: ConditionalRulesRequest) -> dict[str, Any]:
    try:
        return store.conditional_rules_column(
            sheet_name=sheet_name,
            result_col_name=req.result_col_name,
            rules=req.rules,
            default_value=req.default_value,
            mode=req.mode,
            new_sheet_name=req.new_sheet_name,
        )
    except (ValueError, KeyError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# --- Export Endpoints ---


@app.get("/api/export/workbook")
async def export_workbook() -> Response:
    try:
        content = store.export_workbook_xlsx()
        base = Path(store.filename or "workbook.xlsx").stem
        out_name = f"{base}_updated.xlsx"
        return Response(
            content=content,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": _content_disposition(out_name)},
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.get("/api/export/template/{template_id}")
async def export_blank_template(template_id: str, lang: str = "ar") -> Response:
    try:
        content, filename = generate_template_xlsx_bytes(template_id, lang)
        return Response(
            content=content,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": _content_disposition(filename)},
        )
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.get("/api/export/sheet/{fmt}/{sheet_name}")
async def export_sheet(fmt: str, sheet_name: str) -> Response:
    try:
        fmt_l = fmt.lower()
        if fmt_l == "xlsx":
            content = store.export_sheet_xlsx(sheet_name)
            return Response(
                content=content,
                media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                headers={"Content-Disposition": _content_disposition(f"{sheet_name}.xlsx")},
            )
        if fmt_l == "csv":
            content = store.export_sheet_csv(sheet_name)
            return Response(
                content=content,
                media_type="text/csv; charset=utf-8",
                headers={"Content-Disposition": _content_disposition(f"{sheet_name}.csv")},
            )
        if fmt_l == "json":
            content = store.export_sheet_json(sheet_name)
            return Response(
                content=content,
                media_type="application/json; charset=utf-8",
                headers={"Content-Disposition": _content_disposition(f"{sheet_name}.json")},
            )
        raise HTTPException(status_code=400, detail="Format must be xlsx, csv, or json.")
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


# --- Microsoft Graph Auth & Cloud Sync Endpoints ---


@app.get("/api/auth/graph/status")
async def graph_status() -> dict[str, Any]:
    return graph_manager.get_status()


@app.post("/api/auth/graph/token")
async def graph_set_token(req: GraphTokenRequest) -> dict[str, Any]:
    try:
        return await graph_manager.set_manual_token(req.access_token)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/auth/graph/device-code")
async def graph_device_code(req: GraphDeviceCodeRequest) -> dict[str, Any]:
    try:
        # msal performs blocking network I/O -> keep it off the event loop
        return await run_in_threadpool(graph_manager.start_device_code_flow, req.client_id, req.tenant_id)
    except (ValueError, RuntimeError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/auth/graph/signout")
async def graph_signout() -> dict[str, Any]:
    return graph_manager.sign_out()


@app.post("/api/workbook/push-graph")
async def push_to_graph() -> dict[str, Any]:
    if not store.graph_drive_id or not store.graph_item_id:
        raise HTTPException(
            status_code=400,
            detail="This workbook was not loaded via authenticated Microsoft Graph.",
        )
    try:
        xlsx_bytes = store.export_workbook_xlsx()
        result = await graph_manager.push_workbook(store.graph_drive_id, store.graph_item_id, xlsx_bytes)
        store.dirty = False
        return {"synced": True, "name": result.get("name"), "webUrl": result.get("webUrl")}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# --- Frontend Static Hosting & Office Add-in Entry ---

app.mount("/static", StaticFiles(directory=str(FRONTEND_DIR)), name="static")
app.mount("/css", StaticFiles(directory=str(FRONTEND_DIR / "css")), name="css")
app.mount("/js", StaticFiles(directory=str(FRONTEND_DIR / "js")), name="js")
app.mount("/assets", StaticFiles(directory=str(FRONTEND_DIR / "assets")), name="assets")


@app.get("/")
@app.get("/app")
@app.get("/app/")
@app.get("/index.html")
async def serve_index() -> FileResponse:
    return FileResponse(str(FRONTEND_DIR / "index.html"))


@app.get("/landing")
@app.get("/landing/")
@app.get("/landing.html")
async def serve_landing() -> FileResponse:
    return FileResponse(str(FRONTEND_DIR / "landing.html"))


@app.get("/addin")
@app.get("/addin/")
@app.get("/addin.html")
async def serve_addin() -> FileResponse:
    return FileResponse(str(FRONTEND_DIR / "addin.html"))


@app.get("/manifest.xml")
async def serve_manifest() -> FileResponse:
    manifest_path = ROOT_DIR / "addin" / "manifest.xml"
    return FileResponse(
        str(manifest_path),
        media_type="application/xml",
        filename="SheetStudio_Local_Manifest.xml",
    )


@app.get("/SheetStudio_Cloud_Manifest.xml")
async def serve_cloud_manifest() -> Response:
    cloud_path = ROOT_DIR / "addin" / "manifest.cloud.xml"
    target = cloud_path if cloud_path.exists() else (ROOT_DIR / "addin" / "manifest.xml")
    xml_text = target.read_text(encoding="utf-8")
    if cloud_path.exists():
        primary_origin = "https://sheet-studio.m0stafa.dev"
        xml_text = (
            xml_text.replace("https://sheet-studio.m0stafa.dev", primary_origin)
            .replace("https://lordmustafa.github.io/sheet-studio", primary_origin)
            .replace("https://lordmustafa.github.io", primary_origin)
            .replace("__SITE_BASE_URL__", primary_origin)
            .replace("__SITE_ORIGIN__", primary_origin)
        )
    return Response(
        content=xml_text,
        media_type="application/xml; charset=utf-8",
        headers={"Content-Disposition": _content_disposition("SheetStudio_Cloud_Manifest.xml")},
    )


@app.get("/site.webmanifest")
async def serve_webmanifest() -> FileResponse:
    return FileResponse(str(FRONTEND_DIR / "site.webmanifest"), media_type="application/manifest+json")


@app.get("/robots.txt")
async def serve_robots() -> FileResponse:
    return FileResponse(str(FRONTEND_DIR / "robots.txt"), media_type="text/plain")


@app.get("/sitemap.xml")
async def serve_sitemap() -> FileResponse:
    return FileResponse(str(FRONTEND_DIR / "sitemap.xml"), media_type="application/xml")
