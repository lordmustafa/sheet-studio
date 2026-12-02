"""Tests for SheetStudio v2 backend: bug fixes, security hardening, column formats,
cross-sheet analytics, smart single-sheet dashboards and save-dashboard-as-sheet exports."""

from __future__ import annotations

import asyncio
import csv
import inspect
import io
import tempfile
import unittest
import xml.etree.ElementTree as ET
from datetime import date, datetime
from pathlib import Path
from types import SimpleNamespace
from unittest import mock
from urllib.parse import quote

import httpx
import openpyxl
from fastapi.testclient import TestClient

import backend.main as main_module
from backend import excel_fetcher
from backend.column_formats import (
    coerce_value,
    format_display,
    get_excel_num_fmt,
    normalize_format_spec,
    spec_from_excel_number_format,
)
from backend.main import app
from backend.ms_graph import MicrosoftGraphManager
from backend.workbook_store import (
    SheetData,
    WorkbookStore,
    _to_number,
    _xlrd_cell_value,
    csv_safe_value,
    parse_excel_bytes,
)

ROOT = Path(__file__).resolve().parent.parent
ORDERS = "الطلبات"
Q_ORDERS = quote(ORDERS)


def _xlsx_bytes(wb: openpyxl.Workbook) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _fresh_store(sheets: dict[str, tuple[list[str], list[list]]]) -> WorkbookStore:
    store = WorkbookStore(Path(tempfile.mkdtemp()))
    for name, (cols, rows) in sheets.items():
        store.sheets[name] = SheetData(
            name=name,
            columns=list(cols),
            rows=[{"_id": i, "values": dict(zip(cols, r))} for i, r in enumerate(rows, start=1)],
            next_id=len(rows) + 1,
        )
    store.filename = "test.xlsx"
    return store


class ApiTestBase(unittest.TestCase):
    def setUp(self) -> None:
        self.client = TestClient(app)
        r = self.client.post("/api/workbook/load-demo")
        self.assertEqual(r.status_code, 200)

    def upload(self, data: bytes, filename: str = "book.xlsx") -> httpx.Response:
        return self.client.post("/api/workbook/upload", files={"file": (filename, data, "application/octet-stream")})


# ---------------------------------------------------------------------------
# 1. Bug fixes
# ---------------------------------------------------------------------------


class NumberParsingTests(unittest.TestCase):
    def test_to_number_edge_cases(self) -> None:
        cases = {
            "1,234": 1234.0,
            "12,345,678.5": 12345678.5,
            "1,5": None,  # European decimal comma is ambiguous -> not 15
            "1,2,3": None,  # list, not 123
            "USD-20": None,  # hyphenated code / ID, not -20
            "SAR-7": None,
            "USD 20": 20.0,
            "20 USD": 20.0,
            "$1,234.50": 1234.5,
            "-$5": -5.0,
            "د.ع 5000": 5000.0,
            "15%": 15.0,
            "5%3": None,
            "١٢٣٫٥": 123.5,  # Arabic-Indic digits + Arabic decimal separator
            "٠٧٧٠١٢٣٤٥٦٧": None,  # Arabic-Indic phone with leading zero stays text
            "07701012017": None,
            "(1,200)": -1200.0,
            "2026-01-04": None,
            "ORD-2001": None,
            "1e3": 1000.0,
            "abc": None,
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(_to_number(raw), expected)
        self.assertIsNone(_to_number(True))
        self.assertEqual(_to_number(7), 7.0)


class HeaderDetectionTests(ApiTestBase):
    def test_merged_title_banner_is_not_header(self) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Report"
        ws["A1"] = "Quarterly Sales Report 2026"
        ws.merge_cells("A1:D1")
        ws.append(["Item", "Region", "Qty", "Price"])
        ws.append(["Laptop", "North", 3, 900])
        ws.append(["Monitor", "South", 5, 250])
        ws.append(["Mouse", "North", 12, 15])
        resp = self.upload(_xlsx_bytes(wb), "report.xlsx")
        self.assertEqual(resp.status_code, 200)
        sheet = resp.json()["sheets"][0]
        self.assertEqual(sheet["columns"], ["Item", "Region", "Qty", "Price"])
        self.assertEqual(sheet["row_count"], 3)

    def test_vertical_merges_still_propagate_into_data(self) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Group", "Name", "Score"])
        ws.append(["A", "x", 1])
        ws.append([None, "y", 2])
        ws.merge_cells("A2:A3")
        sheets = parse_excel_bytes(_xlsx_bytes(wb), "xlsx")
        sh = next(iter(sheets.values()))
        self.assertEqual([r["values"]["Group"] for r in sh.rows], ["A", "A"])


class CleaningToolTests(ApiTestBase):
    def test_find_replace_uses_literal_replacement(self) -> None:
        store = _fresh_store({"S": (["Path"], [["old"], ["keep"], ["old-old"]])})
        res = store.find_replace("S", "old", r"C:\new\1 \g<0>")
        self.assertEqual(res["replaced_cells"], 2)
        vals = [r["values"]["Path"] for r in store.sheets["S"].rows]
        self.assertEqual(vals[0], r"C:\new\1 \g<0>")
        self.assertEqual(vals[2], r"C:\new\1 \g<0>-C:\new\1 \g<0>")

    def test_find_replace_endpoint_with_backslash(self) -> None:
        r = self.client.post(
            f"/api/sheet/{Q_ORDERS}/tools/find-replace",
            json={"find_text": "مدفوعة", "replace_text": "\\1 paid", "column": "حالة الطلب"},
        )
        self.assertEqual(r.status_code, 200)
        self.assertGreater(r.json()["replaced_cells"], 0)
        q = self.client.post(
            f"/api/sheet/{Q_ORDERS}/query",
            json={"filters": [{"column": "حالة الطلب", "op": "equals", "value": "\\1 paid"}]},
        )
        self.assertEqual(q.json()["filtered_rows"], r.json()["replaced_cells"])

    def test_combine_columns_dedupes_repeatedly(self) -> None:
        store = _fresh_store({"S": (["A", "B", "A + B", "A + B (2)"], [["x", "y", "", ""]])})
        res = store.transform_columns("S", "combine", columns=["A", "B"], separator="-")
        self.assertEqual(res["added_columns"], ["A + B (3)"])
        self.assertEqual(len(set(store.sheets["S"].columns)), len(store.sheets["S"].columns))
        self.assertEqual(store.sheets["S"].rows[0]["values"]["A + B (3)"], "x-y")

    def test_conditional_rollup_allows_empty_ops_without_value(self) -> None:
        store = _fresh_store(
            {
                "Customers": (["ID"], [["C1"], ["C2"]]),
                "Orders": (["Cust", "Amount", "Note"], [["C1", 10, ""], ["C1", 5, "late"], ["C2", 7, ""]]),
            }
        )
        res = store.conditional_rollup(
            "Customers", "ID", "Orders", "Cust", agg="sum", value_col="Amount",
            condition_col="Note", condition_op="empty", condition_val="", result_col_name="Clean",
        )
        vals = {r["values"]["ID"]: r["values"][res["result_column"]] for r in store.sheets["Customers"].rows}
        self.assertEqual(vals, {"C1": 10, "C2": 7})
        res2 = store.conditional_rollup(
            "Customers", "ID", "Orders", "Cust", agg="count",
            condition_col="Note", condition_op="not_empty", condition_val=None, result_col_name="Flagged",
        )
        vals2 = {r["values"]["ID"]: r["values"][res2["result_column"]] for r in store.sheets["Customers"].rows}
        self.assertEqual(vals2, {"C1": 1, "C2": 0})


class PivotAndSortTests(ApiTestBase):
    def test_pivot_grand_total_and_share_before_limit(self) -> None:
        full = self.client.post(
            f"/api/sheet/{Q_ORDERS}/pivot", json={"group_by": "المدينة", "value_col": "صافي المبلغ", "agg": "sum", "limit": 0}
        ).json()
        limited = self.client.post(
            f"/api/sheet/{Q_ORDERS}/pivot", json={"group_by": "المدينة", "value_col": "صافي المبلغ", "agg": "sum", "limit": 2}
        ).json()
        self.assertEqual(len(limited["items"]), 2)
        self.assertGreater(full["total_groups"], 2)
        self.assertAlmostEqual(limited["grand_total"], full["grand_total"], places=2)
        self.assertAlmostEqual(limited["grand_total"], sum(i["value"] for i in full["items"]), places=2)
        self.assertLess(sum(i["share_pct"] for i in limited["items"]), 100.0)
        self.assertEqual(limited["items"][0]["share_pct"], full["items"][0]["share_pct"])

    def test_sort_keeps_blanks_last_in_both_directions(self) -> None:
        store = _fresh_store({"S": (["N"], [[5], [""], [20], [None], [1], ["  "]])})
        for direction, expected in (("asc", [1, 5, 20]), ("desc", [20, 5, 1])):
            res = store.query_sheet("S", sort_by="N", sort_dir=direction)
            vals = [r["values"]["N"] for r in res["rows"]]
            self.assertEqual(vals[:3], expected, direction)
            self.assertTrue(all(v in ("", None, "  ") for v in vals[3:]), direction)

    def test_desc_sort_endpoint_blank_last(self) -> None:
        rows = self.client.post(f"/api/sheet/{Q_ORDERS}/query", json={"page_size": 1}).json()["rows"]
        self.client.patch(f"/api/sheet/{Q_ORDERS}/rows/{rows[0]['_id']}/cell", json={"column": "صافي المبلغ", "value": ""})
        q = self.client.post(
            f"/api/sheet/{Q_ORDERS}/query", json={"sort_by": "صافي المبلغ", "sort_dir": "desc", "page_size": 500}
        ).json()
        self.assertEqual(q["rows"][-1]["values"]["صافي المبلغ"], "")
        self.assertNotEqual(q["rows"][0]["values"]["صافي المبلغ"], "")


class SheetNameTests(ApiTestBase):
    def test_create_sheet_rejects_illegal_names(self) -> None:
        for bad in ("a/b", "x:y", "[q]", "what?", "star*", "back\\slash", "x" * 32, "  ", "'quoted'", "History"):
            with self.subTest(name=bad):
                r = self.client.post("/api/sheets", json={"name": bad, "columns": ["A"]})
                self.assertEqual(r.status_code, 400)

    def test_case_insensitive_duplicates(self) -> None:
        self.assertEqual(self.client.post("/api/sheets", json={"name": "Sales", "columns": ["A"]}).status_code, 200)
        self.assertEqual(self.client.post("/api/sheets", json={"name": "SALES", "columns": ["A"]}).status_code, 400)
        self.assertEqual(self.client.post("/api/sheets", json={"name": "Other", "columns": ["A"]}).status_code, 200)
        self.assertEqual(self.client.post("/api/sheets/Other/rename", json={"new_name": "sales"}).status_code, 400)
        self.assertEqual(self.client.post("/api/sheets/Other/rename", json={"new_name": "bad/name"}).status_code, 400)
        # Case-only rename of the same sheet is allowed
        r = self.client.post("/api/sheets/Sales/rename", json={"new_name": "SALES"})
        self.assertEqual(r.status_code, 200)
        self.assertIn("SALES", [s["name"] for s in r.json()["sheets"]])

    def test_generated_sheet_names_are_excel_safe(self) -> None:
        store = _fresh_store({"S": (["A"], [["x"]])})
        long_name = "Very/Long:Name*With?Illegal[Chars]AndMoreThan31Characters"
        first = store._unique_sheet_name(long_name)
        store.sheets[first] = SheetData(name=first, columns=["A"], rows=[])
        second = store._unique_sheet_name(long_name.upper())
        for n in (first, second):
            self.assertLessEqual(len(n), 31)
            self.assertNotRegex(n, r"[\[\]:\*\?/\\]")
        self.assertNotEqual(first.lower(), second.lower())


class UndoRedoTests(ApiTestBase):
    def test_noop_mutation_keeps_redo_and_undo_marks_dirty(self) -> None:
        store = _fresh_store({"S": (["A"], [["x"], ["y"]])})
        store.patch_cell("S", 1, "A", "changed")
        store.dirty = False
        undo = store.undo("S")
        self.assertTrue(undo["undone"])
        self.assertTrue(store.dirty)
        self.assertTrue(undo["sheet"]["can_redo"])
        # No-op operations must not wipe the redo stack
        self.assertEqual(store.find_replace("S", "zzz", "q")["replaced_cells"], 0)
        self.assertEqual(store.trim_whitespace("S")["cleaned_cells"], 0)
        self.assertEqual(store.delete_rows("S", [999]), 0)
        store.patch_cell("S", 2, "A", "y")
        self.assertTrue(store.sheets["S"].summary_meta()["can_redo"])
        redo = store.redo("S")
        self.assertTrue(redo["redone"])
        self.assertEqual(store.sheets["S"].rows[0]["values"]["A"], "changed")

    def test_undo_restores_column_formats(self) -> None:
        spec = {"type": "currency", "currency_symbol": "$", "decimals": 2}
        r = self.client.post(f"/api/sheet/{Q_ORDERS}/columns/format", json={"column": "صافي المبلغ", "format": spec})
        self.assertEqual(r.status_code, 200)
        self.assertIn("صافي المبلغ", r.json()["sheet"]["column_formats"])
        u = self.client.post(f"/api/sheet/{Q_ORDERS}/undo").json()
        self.assertTrue(u["undone"])
        self.assertNotIn("صافي المبلغ", u["sheet"]["column_formats"])
        self.assertTrue(u["workbook"]["dirty"])
        rd = self.client.post(f"/api/sheet/{Q_ORDERS}/redo").json()
        self.assertEqual(rd["sheet"]["column_formats"]["صافي المبلغ"]["type"], "currency")


class ImportTests(ApiTestBase):
    def test_csv_semicolon_delimiter_sniffing(self) -> None:
        data = "Name;City;Amount\nAli;Baghdad;1200\nSara;Erbil;900\n".encode("utf-8")
        r = self.upload(data, "people.csv")
        self.assertEqual(r.status_code, 200)
        sh = r.json()["sheets"][0]
        self.assertEqual(sh["columns"], ["Name", "City", "Amount"])
        self.assertEqual(sh["row_count"], 2)

    def test_csv_single_column_falls_back_to_comma(self) -> None:
        sheets = parse_excel_bytes("Only\nA\nB\n".encode(), "csv", "one.csv")
        sh = next(iter(sheets.values()))
        self.assertEqual(sh.columns, ["Only"])
        self.assertEqual(len(sh.rows), 2)

    def test_xlrd_boolean_and_error_cells(self) -> None:
        import xlrd

        self.assertIs(_xlrd_cell_value(SimpleNamespace(ctype=xlrd.XL_CELL_BOOLEAN, value=1), 0), True)
        self.assertIs(_xlrd_cell_value(SimpleNamespace(ctype=xlrd.XL_CELL_BOOLEAN, value=0), 0), False)
        self.assertEqual(_xlrd_cell_value(SimpleNamespace(ctype=xlrd.XL_CELL_ERROR, value=0x07), 0), "#DIV/0!")
        self.assertIsNone(_xlrd_cell_value(SimpleNamespace(ctype=xlrd.XL_CELL_EMPTY, value=""), 0))

    def test_import_seeds_column_formats_from_number_format(self) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Amount", "Rate", "When", "Qty"])
        for amt, rate, when, qty in ((1500.5, 0.15, datetime(2026, 1, 5), 3), (99, 0.075, datetime(2026, 2, 1), 4)):
            ws.append([amt, rate, when, qty])
        for row in ws.iter_rows(min_row=2):
            row[0].number_format = '"$"#,##0.00'
            row[1].number_format = "0.0%"
            row[2].number_format = "yyyy-mm-dd"
            row[3].number_format = "#,##0"
        sh = next(iter(parse_excel_bytes(_xlsx_bytes(wb), "xlsx").values()))
        fm = sh.column_formats
        self.assertEqual(fm["Amount"]["type"], "currency")
        self.assertEqual(fm["Amount"]["currency_symbol"], "$")
        self.assertEqual(fm["Rate"]["type"], "percentage")
        self.assertEqual(fm["Rate"]["percent_scale"], "fraction")
        self.assertEqual(fm["Rate"]["decimals"], 1)
        self.assertEqual(fm["When"]["type"], "date")
        self.assertEqual(fm["Qty"]["type"], "integer")
        meta = sh.summary_meta()
        self.assertEqual(meta["column_types"]["Amount"], "currency")
        self.assertIn("Rate", meta["numeric_columns"])


class AnalyticsKpiTests(ApiTestBase):
    def test_rate_columns_use_average(self) -> None:
        targets = quote("الأهداف الشهرية")
        data = self.client.get(f"/api/sheet/{targets}/analytics").json()
        kpi = next(k for k in data["kpis"] if k["column"] == "نسبة الإنجاز %")
        self.assertTrue(kpi["is_rate"])
        self.assertEqual(kpi["agg"], "avg")
        self.assertEqual(kpi["value"], kpi["avg"])
        sales = next(k for k in data["kpis"] if k["column"] == "المبيعات الفعلية")
        self.assertEqual(sales["agg"], "sum")
        self.assertEqual(sales["value"], sales["sum"])


# ---------------------------------------------------------------------------
# 2. Security hardening
# ---------------------------------------------------------------------------


class FormulaInjectionTests(ApiTestBase):
    def test_csv_and_xlsx_escape_formula_strings(self) -> None:
        self.client.post("/api/sheets", json={"name": "Inj", "columns": ["Payload", "Num"]})
        payloads = ["=HYPERLINK(\"http://evil\",\"x\")", "+cmd|' /C calc'!A0", "@SUM(1+1)", "-2+3+cmd", "-12.5", "safe"]
        for p in payloads:
            self.client.post("/api/sheet/Inj/rows", json={"values": {"Payload": p, "Num": 1}})
        # Values like "-12.5" are coerced to numbers on input; force a numeric-looking string too
        csv_text = self.client.get("/api/export/sheet/csv/Inj").content.decode("utf-8-sig")
        col = [row[0] for row in csv.reader(io.StringIO(csv_text))][1:]
        self.assertEqual(col[0], "'=HYPERLINK(\"http://evil\",\"x\")")
        self.assertEqual(col[1], "'+cmd|' /C calc'!A0")
        self.assertEqual(col[2], "'@SUM(1+1)")
        self.assertEqual(col[3], "'-2+3+cmd")
        self.assertEqual(col[4], "-12.5")
        self.assertEqual(col[5], "safe")
        self.assertEqual(csv_safe_value("-7"), "-7")

        x = self.client.get("/api/export/sheet/xlsx/Inj")
        wb = openpyxl.load_workbook(io.BytesIO(x.content))
        ws = wb.active
        cell = ws.cell(2, 1)
        self.assertEqual(cell.data_type, "s")
        self.assertEqual(cell.value, payloads[0])
        wb.close()


class CorsUploadAndRequestTests(ApiTestBase):
    def test_cors_only_allows_local_and_github_pages(self) -> None:
        for origin in ("http://localhost:8000", "https://127.0.0.1:3000", "https://lordmustafa.github.io"):
            r = self.client.get("/api/health", headers={"Origin": origin})
            self.assertEqual(r.headers.get("access-control-allow-origin"), origin)
            self.assertNotEqual(r.headers.get("access-control-allow-credentials"), "true")
        for origin in ("https://evil.example.com", "http://localhost.evil.com", "https://github.io.evil.com"):
            r = self.client.get("/api/health", headers={"Origin": origin})
            self.assertIsNone(r.headers.get("access-control-allow-origin"), origin)

    def test_upload_size_cap(self) -> None:
        with mock.patch.object(main_module, "MAX_UPLOAD_BYTES", 1024):
            r = self.upload(b"a,b\n" + b"1,2\n" * 600, "big.csv")
        self.assertEqual(r.status_code, 413)
        self.assertEqual(r.json()["detail"]["code"], "FILE_TOO_LARGE")

    def test_delete_column_uses_validated_body(self) -> None:
        self.assertEqual(self.client.post(f"/api/sheet/{Q_ORDERS}/columns/delete", json={}).status_code, 422)
        r = self.client.post(f"/api/sheet/{Q_ORDERS}/columns/delete", json={"name": "حالة الطلب"})
        self.assertEqual(r.status_code, 200)
        self.assertNotIn("حالة الطلب", r.json()["sheet"]["columns"])


class SsrfAndDownloadCapTests(unittest.TestCase):
    def test_private_targets_are_blocked(self) -> None:
        for url in (
            "http://127.0.0.1:8000/file.xlsx",
            "http://localhost/file.xlsx",
            "http://169.254.169.254/latest/meta-data",
            "http://10.0.0.5/x.xlsx",
            "http://192.168.1.10/x.csv",
            "http://[::1]/x.xlsx",
            "http://[::ffff:127.0.0.1]/x.xlsx",
        ):
            with self.subTest(url=url):
                with self.assertRaises(excel_fetcher.ExcelFetchError) as ctx:
                    asyncio.run(excel_fetcher.fetch_excel_from_url(url))
                self.assertEqual(ctx.exception.code, "BLOCKED_URL")

    def test_load_url_endpoint_reports_blocked(self) -> None:
        r = TestClient(app).post("/api/workbook/load-url", json={"url": "http://127.0.0.1/secret.xlsx"})
        self.assertEqual(r.status_code, 400)
        self.assertEqual(r.json()["detail"]["code"], "BLOCKED_URL")

    def test_redirect_to_private_host_is_blocked(self) -> None:
        def handler(request: httpx.Request) -> httpx.Response:
            if request.url.host == "93.184.216.34":
                return httpx.Response(302, headers={"location": "http://127.0.0.1/internal.xlsx"})
            return httpx.Response(200, content=b"PK\x03\x04secret")

        async def run() -> None:
            async with httpx.AsyncClient(
                transport=httpx.MockTransport(handler),
                follow_redirects=True,
                event_hooks={"request": [excel_fetcher._ssrf_request_hook]},
            ) as client:
                await excel_fetcher._get_capped(client, "http://93.184.216.34/file.xlsx")

        with self.assertRaises(excel_fetcher.ExcelFetchError) as ctx:
            asyncio.run(run())
        self.assertEqual(ctx.exception.code, "BLOCKED_URL")

    def test_download_size_cap(self) -> None:
        def handler(request: httpx.Request) -> httpx.Response:
            return httpx.Response(200, content=b"PK\x03\x04" + b"0" * 5000)

        async def run() -> httpx.Response:
            async with httpx.AsyncClient(transport=httpx.MockTransport(handler)) as client:
                return await excel_fetcher._get_capped(client, "http://93.184.216.34/file.xlsx")

        with mock.patch.object(excel_fetcher, "MAX_DOWNLOAD_BYTES", 1000):
            with self.assertRaises(excel_fetcher.ExcelFetchError) as ctx:
                asyncio.run(run())
        self.assertEqual(ctx.exception.code, "FILE_TOO_LARGE")
        self.assertEqual(ctx.exception.status_code, 413)
        resp = asyncio.run(run())  # under the default 50 MB cap
        self.assertTrue(resp.content.startswith(b"PK"))


class GraphStateTests(unittest.TestCase):
    def test_stale_device_flow_cannot_overwrite_sign_out(self) -> None:
        mgr = MicrosoftGraphManager()
        flow = {"user_code": "ABC", "verification_uri": "https://microsoft.com/devicelogin", "message": "go"}
        with mgr._lock:
            mgr._generation += 1
            gen = mgr._generation
            mgr.state.pending_flow = flow
            mgr.state.flow_status = "pending"
        mgr.sign_out()
        fake_app = SimpleNamespace(acquire_token_by_device_flow=lambda f: {"access_token": "tok", "id_token_claims": {}})
        mgr._complete_device_flow(fake_app, flow, gen)
        status = mgr.get_status()
        self.assertFalse(status["connected"])
        self.assertEqual(status["flow_status"], "idle")

    def test_current_device_flow_still_completes(self) -> None:
        mgr = MicrosoftGraphManager()
        flow = {"user_code": "ABC"}
        with mgr._lock:
            mgr._generation += 1
            gen = mgr._generation
            mgr.state.pending_flow = flow
            mgr.state.flow_status = "pending"
        fake_app = SimpleNamespace(
            acquire_token_by_device_flow=lambda f: {"access_token": "tok", "id_token_claims": {"name": "Ali"}}
        )
        mgr._complete_device_flow(fake_app, flow, gen)
        self.assertTrue(mgr.get_status()["connected"])
        self.assertEqual(mgr.get_status()["account_name"], "Ali")

    def test_manual_token_is_async(self) -> None:
        self.assertTrue(inspect.iscoroutinefunction(MicrosoftGraphManager.set_manual_token))


class ManifestTests(unittest.TestCase):
    def test_excel_api_min_version(self) -> None:
        ns = {"o": "http://schemas.microsoft.com/office/appforoffice/1.1"}
        for name in ("manifest.xml", "manifest.cloud.xml"):
            root = ET.parse(ROOT / "addin" / name).getroot()
            excel_set = root.find(".//o:Requirements/o:Sets/o:Set[@Name='ExcelApi']", ns)
            self.assertIsNotNone(excel_set, name)
            self.assertEqual(excel_set.attrib["MinVersion"], "1.4", name)


# ---------------------------------------------------------------------------
# 3. Column format & data type editing
# ---------------------------------------------------------------------------


class ColumnFormatUnitTests(unittest.TestCase):
    def test_excel_number_formats(self) -> None:
        self.assertEqual(get_excel_num_fmt({"type": "currency", "decimals": 2, "currency_symbol": "$"}), '"$"#,##0.00')
        self.assertEqual(
            get_excel_num_fmt({"type": "currency", "decimals": 0, "currency_symbol": "د.ع", "currency_position": "suffix"}),
            '#,##0 "د.ع"',
        )
        self.assertEqual(get_excel_num_fmt({"type": "percentage", "decimals": 1, "thousands": False}), "0.0%")
        self.assertEqual(get_excel_num_fmt({"type": "integer"}), "#,##0")
        self.assertEqual(get_excel_num_fmt({"type": "number", "decimals": 2, "negative_style": "parens"}), "#,##0.00;(#,##0.00)")
        self.assertEqual(get_excel_num_fmt({"type": "date", "date_format": "DD/MM/YYYY"}), "dd/mm/yyyy")
        self.assertEqual(get_excel_num_fmt({"type": "datetime"}), "yyyy-mm-dd hh:mm")
        self.assertEqual(get_excel_num_fmt({"type": "text"}), "@")

    def test_display_and_coercion(self) -> None:
        cur = normalize_format_spec({"type": "currency", "currency_symbol": "$", "decimals": 2})
        self.assertEqual(format_display(4500, cur), "$4,500.00")
        self.assertEqual(format_display(-4500, {**cur, "negative_style": "parens"}), "($4,500.00)")
        iqd = {"type": "currency", "currency_symbol": "د.ع", "currency_position": "suffix", "decimals": 0}
        self.assertEqual(format_display(25000, iqd), "25,000 د.ع")
        pct = normalize_format_spec({"type": "percentage", "decimals": 1, "percent_scale": "fraction"})
        self.assertEqual(format_display(0.125, pct), "12.5%")
        self.assertEqual(coerce_value("15%", pct), (True, 0.15, ""))
        self.assertEqual(coerce_value(15, pct, percent_scale="whole"), (True, 0.15, ""))
        d = normalize_format_spec({"type": "date", "date_format": "DD/MM/YYYY"})
        self.assertEqual(coerce_value("25/12/2026", d)[1], "2026-12-25")
        self.assertEqual(coerce_value("03/04/2026", d)[1], "2026-04-03")
        self.assertEqual(coerce_value("03/04/2026", {**d, "date_format": "MM/DD/YYYY"})[1], "2026-03-04")
        self.assertEqual(coerce_value(46000, d)[1], "2025-12-09")  # Excel serial date
        self.assertEqual(format_display("2026-12-25", d), "25/12/2026")
        self.assertFalse(coerce_value("not a date", d)[0])
        b = normalize_format_spec({"type": "boolean", "bool_style": "yes_no"})
        self.assertEqual(coerce_value("نعم", b)[1], True)
        self.assertEqual(coerce_value("no", b)[1], False)
        self.assertEqual(format_display(True, b, "ar"), "نعم")
        self.assertEqual(format_display(False, {**b, "bool_style": "check"}), "✗")
        self.assertFalse(coerce_value("maybe", b)[0])
        self.assertEqual(coerce_value("12.7", normalize_format_spec({"type": "integer"}))[1], 13)
        with self.assertRaises(ValueError):
            normalize_format_spec({"type": "emoji"})

    def test_spec_from_excel_number_format(self) -> None:
        self.assertIsNone(spec_from_excel_number_format("General", 5))
        self.assertEqual(spec_from_excel_number_format('#,##0.00 "د.ع"', 5)["currency_position"], "suffix")
        self.assertEqual(spec_from_excel_number_format("[$€-407]#,##0.00", 5)["currency_symbol"], "€")
        self.assertEqual(spec_from_excel_number_format("dd/mm/yyyy", datetime(2026, 1, 1))["date_format"], "DD/MM/YYYY")
        self.assertEqual(spec_from_excel_number_format("yyyy-mm-dd hh:mm", datetime(2026, 1, 1))["type"], "datetime")


class ColumnFormatApiTests(ApiTestBase):
    def test_preview_and_apply_currency_then_export(self) -> None:
        spec = {"type": "currency", "decimals": 2, "thousands": True, "currency_symbol": "$", "currency_position": "prefix"}
        p = self.client.post(
            f"/api/sheet/{Q_ORDERS}/columns/format/preview",
            json={"column": "صافي المبلغ", "format": spec, "convert_values": True, "on_error": "keep", "default_value": ""},
        )
        self.assertEqual(p.status_code, 200)
        pv = p.json()
        for key in ("column", "inferred_type", "target_type", "total_rows", "non_empty_rows", "convertible_count",
                    "failed_count", "failed_samples", "samples", "excel_num_fmt"):
            self.assertIn(key, pv)
        self.assertEqual(pv["inferred_type"], "number")
        self.assertEqual(pv["target_type"], "currency")
        self.assertEqual(pv["total_rows"], 80)
        self.assertEqual(pv["convertible_count"], 80)
        self.assertEqual(pv["failed_count"], 0)
        self.assertEqual(pv["excel_num_fmt"], '"$"#,##0.00')
        s0 = pv["samples"][0]
        self.assertTrue(s0["after_display"].startswith("$"))
        self.assertEqual(set(s0), {"row_id", "before", "after_raw", "after_display", "ok"})

        a = self.client.post(f"/api/sheet/{Q_ORDERS}/columns/format", json={"column": "صافي المبلغ", "format": spec})
        self.assertEqual(a.status_code, 200)
        ap = a.json()
        self.assertEqual(ap["converted_count"], 80)
        self.assertEqual(ap["failed_count"], 0)
        self.assertEqual(ap["format"]["type"], "currency")
        self.assertEqual(ap["sheet"]["column_types"]["صافي المبلغ"], "currency")
        self.assertEqual(ap["sheet"]["column_formats"]["صافي المبلغ"]["currency_symbol"], "$")
        self.assertIn("صافي المبلغ", ap["sheet"]["numeric_columns"])
        self.assertFalse(ap["sheet"]["is_dashboard"])
        self.assertTrue(ap["workbook"]["dirty"])

        # Formats are reported on every sheet meta (workbook overview + query)
        wb_meta = self.client.get("/api/workbook").json()
        orders_meta = next(s for s in wb_meta["sheets"] if s["name"] == ORDERS)
        self.assertEqual(orders_meta["column_formats"]["صافي المبلغ"]["type"], "currency")
        q = self.client.post(f"/api/sheet/{Q_ORDERS}/query", json={}).json()
        self.assertIn("صافي المبلغ", q["filtered_totals"])

        x = self.client.get(f"/api/export/sheet/xlsx/{Q_ORDERS}")
        wb = openpyxl.load_workbook(io.BytesIO(x.content))
        ws = wb.active
        headers = [c.value for c in ws[1]]
        col_idx = headers.index("صافي المبلغ") + 1
        cell = ws.cell(2, col_idx)
        self.assertEqual(cell.number_format, '"$"#,##0.00')
        self.assertIsInstance(cell.value, (int, float))
        wb.close()

    def test_percentage_date_boolean_batch_and_export_types(self) -> None:
        targets = quote("الأهداف الشهرية")
        r = self.client.post(
            f"/api/sheet/{targets}/columns/format",
            json={
                "columns": [
                    {"column": "نسبة الإنجاز %", "format": {"type": "percentage", "decimals": 1, "percent_scale": "auto"}},
                    {"column": "الشهر", "format": {"type": "date", "date_format": "YYYY-MM-DD"}, "on_error": "keep"},
                ]
            },
        )
        self.assertEqual(r.status_code, 200)
        body = r.json()
        self.assertEqual(len(body["results"]), 2)
        self.assertEqual(body["sheet"]["column_formats"]["نسبة الإنجاز %"]["percent_scale"], "fraction")
        rows = self.client.post(f"/api/sheet/{targets}/query", json={"page_size": 5}).json()["rows"]
        pct_val = rows[0]["values"]["نسبة الإنجاز %"]
        self.assertLessEqual(abs(pct_val), 2.0)  # 95 -> 0.95 canonical fraction
        # "2026-01" month strings are not full dates -> kept as-is and counted as failures
        self.assertEqual(rows[0]["values"]["الشهر"], "2026-01")
        self.assertGreater(body["failed_count"], 0)

        # Explicit text dates with on_error=blank
        self.client.post("/api/sheets", json={"name": "Typed", "columns": ["When", "Flag", "Price"]})
        for when, flag, price in (("25/12/2026", "yes", "1,250"), ("bad", "no", "x"), ("2026-01-05", "نعم", "99.5")):
            self.client.post("/api/sheet/Typed/rows", json={"values": {"When": when, "Flag": flag, "Price": price}})
        prev = self.client.post(
            "/api/sheet/Typed/columns/format/preview",
            json={"column": "When", "format": {"type": "date", "date_format": "DD/MM/YYYY"}, "on_error": "blank"},
        ).json()
        self.assertEqual(prev["failed_count"], 1)
        self.assertEqual(prev["failed_samples"][0]["raw"], "bad")
        self.assertEqual(prev["samples"][0]["after_display"], "25/12/2026")
        self.assertEqual(prev["excel_num_fmt"], "dd/mm/yyyy")
        res = self.client.post(
            "/api/sheet/Typed/columns/format",
            json={
                "columns": [
                    {"column": "When", "format": {"type": "date", "date_format": "DD/MM/YYYY"}, "on_error": "blank"},
                    {"column": "Flag", "format": {"type": "boolean"}},
                    {"column": "Price", "format": {"type": "number", "decimals": 2}, "on_error": "default", "default_value": 0},
                ]
            },
        ).json()
        self.assertEqual(res["failed_count"], 2)
        vals = [r["values"] for r in self.client.post("/api/sheet/Typed/query", json={}).json()["rows"]]
        self.assertEqual([v["When"] for v in vals], ["2026-12-25", "", "2026-01-05"])
        self.assertEqual([v["Flag"] for v in vals], [True, False, True])
        self.assertEqual([v["Price"] for v in vals], [1250, 0, 99.5])

        wb = openpyxl.load_workbook(io.BytesIO(self.client.get("/api/export/workbook").content))
        ws = wb["Typed"]
        self.assertIsInstance(ws["A2"].value, datetime)
        self.assertEqual(ws["A2"].value.date(), date(2026, 12, 25))
        self.assertEqual(ws["A2"].number_format, "dd/mm/yyyy")
        self.assertIs(ws["B2"].value, True)
        self.assertEqual(ws["C2"].number_format, "#,##0.00")
        tws = wb["الأهداف الشهرية"]
        hdr = [c.value for c in tws[1]]
        pc = tws.cell(2, hdr.index("نسبة الإنجاز %") + 1)
        self.assertEqual(pc.number_format, "#,##0.0%")
        self.assertLessEqual(pc.value, 2.0)
        wb.close()

    def test_format_errors(self) -> None:
        r = self.client.post(f"/api/sheet/{Q_ORDERS}/columns/format", json={"column": "nope", "format": {"type": "number"}})
        self.assertEqual(r.status_code, 404)
        r = self.client.post(f"/api/sheet/{Q_ORDERS}/columns/format", json={"column": "الكمية", "format": {"type": "emoji"}})
        self.assertEqual(r.status_code, 400)
        r = self.client.post(f"/api/sheet/{Q_ORDERS}/columns/format/preview", json={})
        self.assertEqual(r.status_code, 400)

    def test_format_follows_column_rename_and_delete(self) -> None:
        self.client.post(f"/api/sheet/{Q_ORDERS}/columns/format", json={"column": "الكمية", "format": {"type": "integer"}})
        r = self.client.post(f"/api/sheet/{Q_ORDERS}/columns/rename", json={"old_name": "الكمية", "new_name": "Qty"})
        self.assertEqual(r.json()["sheet"]["column_formats"]["Qty"]["type"], "integer")
        r = self.client.post(f"/api/sheet/{Q_ORDERS}/columns/delete", json={"name": "Qty"})
        self.assertNotIn("Qty", r.json()["sheet"]["column_formats"])


# ---------------------------------------------------------------------------
# 4. Cross-sheet analytics
# ---------------------------------------------------------------------------


class CrossAnalyticsTests(ApiTestBase):
    def test_cross_analytics_contract_and_relationships(self) -> None:
        r = self.client.get("/api/workbook/cross-analytics")
        self.assertEqual(r.status_code, 200)
        data = r.json()
        for key in ("workbook_summary", "sheets_comparison", "relationships", "shared_columns",
                    "metric_comparison", "charts", "insights"):
            self.assertIn(key, data)
        ws = data["workbook_summary"]
        self.assertEqual(ws["sheet_count"], 7)
        self.assertEqual(ws["analyzed_sheets"], 7)
        self.assertGreaterEqual(ws["total_rows"], 260)
        self.assertTrue(0 <= ws["health_score"] <= 100)
        hb = ws["health_breakdown"]
        self.assertEqual(set(hb), {"completeness", "type_consistency", "uniqueness", "key_integrity",
                                   "header_quality", "outlier_stability"})
        self.assertAlmostEqual(sum(hb.values()), ws["health_score"], delta=1.0)

        rels = data["relationships"]
        cust = next(x for x in rels if x["from_sheet"] == ORDERS and x["from_col"] == "رمز العميل" and x["to_sheet"] == "العملاء")
        self.assertEqual(cust["overlap_pct"], 100.0)
        self.assertEqual(cust["cardinality"], "N:1")
        self.assertEqual(cust["orphan_count"], 0)
        self.assertGreaterEqual(cust["confidence"], 80)
        bank = next(x for x in rels if {x["from_sheet"], x["to_sheet"]} == {"كشف البنك للمطابقة", ORDERS})
        self.assertEqual(bank["from_sheet"], "كشف البنك للمطابقة")
        self.assertEqual(bank["orphan_count"], 2)
        self.assertEqual(set(bank["orphan_samples"]), {"ORD-2098", "ORD-2099"})
        for rel in rels:
            for key in ("from_sheet", "from_col", "to_sheet", "to_col", "matched_keys", "from_unique", "to_unique",
                        "overlap_pct", "cardinality", "orphan_count", "orphan_samples", "confidence"):
                self.assertIn(key, rel)

        comp = next(s for s in data["sheets_comparison"] if s["name"] == ORDERS)
        self.assertEqual(comp["row_count"], 80)
        self.assertEqual(comp["primary_metric_col"], "صافي المبلغ")
        self.assertIn("التاريخ", comp["date_cols"])
        self.assertIn("المدينة", comp["category_cols"])
        self.assertLessEqual(comp["primary_metric_min"], comp["primary_metric_median"])
        self.assertLessEqual(comp["primary_metric_median"], comp["primary_metric_max"])

        self.assertTrue(any(sc["normalized"] == "المدينة" for sc in data["shared_columns"]))
        charts = data["charts"]
        self.assertEqual(len(charts["rows_by_sheet"]), 7)
        self.assertEqual(len(charts["health_radar"]), 6)
        for item in charts["health_radar"]:
            self.assertTrue({"label_ar", "label_en", "label", "value"} <= set(item))
        for ins in data["insights"]:
            self.assertTrue({"severity", "category", "title_ar", "title_en", "detail_ar", "detail_en"} <= set(ins))
        self.assertTrue(any(i["severity"] == "warning" for i in data["insights"]))  # orphan warning

    def test_cross_analytics_post_filters_and_metrics(self) -> None:
        r = self.client.post(
            "/api/workbook/cross-analytics",
            json={
                "sheets": [ORDERS, "العملاء"],
                "metric_requests": [
                    {"sheet": ORDERS, "column": "صافي المبلغ", "agg": "sum"},
                    {"sheet": "المصروفات التشغيلية", "column": "المبلغ", "agg": "avg"},
                    {"sheet": "missing", "column": "x", "agg": "sum"},
                ],
            },
        )
        self.assertEqual(r.status_code, 200)
        data = r.json()
        self.assertEqual(data["workbook_summary"]["analyzed_sheets"], 2)
        self.assertEqual({s["name"] for s in data["sheets_comparison"]}, {ORDERS, "العملاء"})
        mc = data["metric_comparison"]
        self.assertEqual(len(mc), 2)
        orders_total = self.client.post(
            f"/api/sheet/{Q_ORDERS}/pivot", json={"group_by": "المدينة", "value_col": "صافي المبلغ", "agg": "sum", "limit": 0}
        ).json()["grand_total"]
        self.assertAlmostEqual(mc[0]["value"], orders_total, places=2)
        self.assertEqual(mc[0]["row_count"], 80)
        self.assertEqual(mc[1]["agg"], "avg")

    def test_dashboard_sheets_excluded_by_default(self) -> None:
        self.client.post("/api/dashboards/save-as-sheet", json={"scope": "sheet", "sheet_name": ORDERS})
        data = self.client.get("/api/workbook/cross-analytics").json()
        self.assertEqual(data["workbook_summary"]["sheet_count"], 8)
        self.assertEqual(data["workbook_summary"]["analyzed_sheets"], 7)


# ---------------------------------------------------------------------------
# 5. Smart single-sheet dashboard
# ---------------------------------------------------------------------------


class SmartDashboardTests(ApiTestBase):
    def dash(self, body: dict, sheet: str = Q_ORDERS) -> dict:
        r = self.client.post(f"/api/sheet/{sheet}/smart-dashboard", json=body)
        self.assertEqual(r.status_code, 200, r.text)
        return r.json()

    def test_auto_dashboard_contract(self) -> None:
        d = self.dash({})
        self.assertEqual(d["sheet"], ORDERS)
        self.assertEqual(d["total_rows"], 80)
        self.assertEqual(d["filtered_rows"], 80)
        self.assertEqual(d["filter_ratio_pct"], 100.0)
        self.assertEqual(len(d["charts"]), 4)
        self.assertGreaterEqual(len({c["type"] for c in d["charts"]}), 3)
        k0 = d["kpis"][0]
        self.assertEqual(k0["id"], "kpi_rows")
        self.assertEqual(k0["value"], 80)
        for k in d["kpis"]:
            self.assertTrue({"id", "label_ar", "label_en", "value", "formatted", "sub_ar", "sub_en", "column", "agg", "tone"} <= set(k))
        for ch in d["charts"]:
            self.assertTrue({"id", "title_ar", "title_en", "type", "x_col", "y_col", "series_col", "agg", "grand_total",
                             "items", "series", "labels", "points", "bins"} <= set(ch))
        self.assertEqual(d["date_slicer"]["column"], "التاريخ")
        self.assertLessEqual(d["date_slicer"]["min"], d["date_slicer"]["max"])
        self.assertIsNotNone(d["numeric_slicer"])
        self.assertTrue(any(s["column"] == "المدينة" for s in d["slicer_defs"]))
        for ins in d["insights"]:
            self.assertTrue({"severity", "category", "title_ar", "title_en", "detail_ar", "detail_en", "filter_hint"} <= set(ins))
        self.assertTrue(d["insights"])

    def test_slicers_date_and_numeric_ranges(self) -> None:
        d = self.dash({"slicers": {"المدينة": ["بغداد", "أربيل"]}})
        self.assertLess(d["filtered_rows"], 80)
        self.assertGreater(d["filtered_rows"], 0)
        city = next(s for s in d["slicer_defs"] if s["column"] == "المدينة")
        self.assertEqual(city["type"], "category")
        selected = [o for o in city["options"] if o["selected"]]
        self.assertEqual({o["value"] for o in selected}, {"بغداد", "أربيل"})
        self.assertEqual(sum(o["count"] for o in selected), d["filtered_rows"])
        # Cross-filtered: the city slicer still lists unselected cities with their counts
        self.assertGreater(len(city["options"]), len(selected))
        self.assertEqual(sum(o["count"] for o in city["options"]), 80)

        d2 = self.dash({"date_range": {"column": "التاريخ", "from": "2026-02-01", "to": "2026-03-31"}})
        self.assertLess(d2["filtered_rows"], 80)
        rows = self.client.post(f"/api/sheet/{Q_ORDERS}/query", json={"page_size": 500}).json()["rows"]
        expected = sum(1 for r in rows if "2026-02-01" <= str(r["values"]["التاريخ"])[:10] <= "2026-03-31")
        self.assertEqual(d2["filtered_rows"], expected)

        d3 = self.dash({"numeric_range": {"column": "صافي المبلغ", "min": 5000, "max": None}})
        expected3 = sum(1 for r in rows if (_to_number(r["values"]["صافي المبلغ"]) or 0) >= 5000)
        self.assertEqual(d3["filtered_rows"], expected3)

        d4 = self.dash({"filters": [{"column": "حالة الطلب", "op": "equals", "value": "مدفوعة"}], "search": "بغداد"})
        self.assertLess(d4["filtered_rows"], 80)

    def test_all_twelve_chart_types(self) -> None:
        specs = []
        for t in ("bar", "hbar", "line", "area", "pie", "donut", "stacked_bar", "grouped_bar", "histogram", "funnel", "radar"):
            specs.append({
                "id": t, "title": "", "type": t,
                "x_col": "التاريخ" if t in ("line", "area") else "المدينة",
                "y_col": "صافي المبلغ",
                "series_col": "حالة الطلب" if t in ("stacked_bar", "grouped_bar") else "",
                "agg": "sum", "limit": 12,
            })
        specs.append({"id": "scatter", "type": "scatter", "x_col": "الكمية", "y_col": "صافي المبلغ", "agg": "sum"})
        d = self.dash({"chart_specs": specs})
        charts = {c["id"]: c for c in d["charts"]}
        self.assertEqual(len(charts), 12)
        for cid in ("bar", "hbar", "pie", "donut", "funnel", "radar", "line", "area"):
            self.assertTrue(charts[cid]["items"], cid)
            self.assertTrue({"label", "value", "count", "share_pct"} <= set(charts[cid]["items"][0]), cid)
        bar = charts["bar"]
        self.assertAlmostEqual(sum(i["value"] for i in bar["items"]), bar["grand_total"], places=1)
        line_labels = [i["label"] for i in charts["line"]["items"]]
        self.assertEqual(line_labels, sorted(line_labels))  # chronological, not by value
        for cid in ("stacked_bar", "grouped_bar"):
            ch = charts[cid]
            self.assertTrue(ch["labels"])
            self.assertGreaterEqual(len(ch["series"]), 2)
            for s in ch["series"]:
                self.assertEqual(len(s["values"]), len(ch["labels"]))
        sc = charts["scatter"]
        self.assertEqual(len(sc["points"]), 80)
        self.assertTrue({"x", "y", "label", "row_id"} <= set(sc["points"][0]))
        self.assertEqual(sc["x_label"], "الكمية")
        self.assertEqual(sc["y_label"], "صافي المبلغ")
        hist = charts["histogram"]
        self.assertTrue(hist["bins"])
        self.assertEqual(sum(b["count"] for b in hist["bins"]), 80)
        self.assertEqual(len(hist["items"]), len(hist["bins"]))
        self.assertTrue({"label", "min", "max", "count", "share_pct"} <= set(hist["bins"][0]))

    def test_limit_keeps_grand_total_of_all_groups(self) -> None:
        d = self.dash({"chart_specs": [{"id": "c", "type": "bar", "x_col": "المدينة", "y_col": "صافي المبلغ", "agg": "sum", "limit": 2}]})
        ch = d["charts"][0]
        self.assertEqual(len(ch["items"]), 2)
        pivot = self.client.post(
            f"/api/sheet/{Q_ORDERS}/pivot", json={"group_by": "المدينة", "value_col": "صافي المبلغ", "agg": "sum", "limit": 0}
        ).json()
        self.assertAlmostEqual(ch["grand_total"], pivot["grand_total"], places=1)

    def test_dashboard_errors_and_other_sheets(self) -> None:
        r = self.client.post(f"/api/sheet/{Q_ORDERS}/smart-dashboard", json={"chart_specs": [{"type": "sunburst", "x_col": "المدينة"}]})
        self.assertEqual(r.status_code, 400)
        self.assertEqual(self.client.post("/api/sheet/missing/smart-dashboard", json={}).status_code, 404)
        bad_col = self.dash({"chart_specs": [{"id": "x", "type": "bar", "x_col": "nope", "y_col": "صافي المبلغ"}]})
        self.assertEqual(bad_col["charts"][0]["items"], [])
        wb = self.client.get("/api/workbook").json()
        for sh in wb["sheets"]:
            d = self.dash({}, quote(sh["name"]))
            self.assertEqual(len(d["charts"]), 4, sh["name"])
        self.client.post("/api/sheets", json={"name": "Empty", "columns": ["A", "B"]})
        empty = self.dash({}, "Empty")
        self.assertEqual(empty["filtered_rows"], 0)
        self.assertIsNone(empty["date_slicer"])

    def test_rate_kpis_use_average_and_formats(self) -> None:
        targets = quote("الأهداف الشهرية")
        self.client.post(
            f"/api/sheet/{targets}/columns/format",
            json={"column": "المبيعات الفعلية", "format": {"type": "currency", "currency_symbol": "$", "decimals": 0}},
        )
        d = self.dash({}, targets)
        rate = [k for k in d["kpis"] if k["column"] == "نسبة الإنجاز %"]
        self.assertTrue(rate)
        self.assertEqual(rate[0]["agg"], "avg")
        sales = [k for k in d["kpis"] if k["column"] == "المبيعات الفعلية" and k["agg"] == "sum"]
        self.assertTrue(sales)
        self.assertTrue(sales[0]["formatted"].startswith("$"))


# ---------------------------------------------------------------------------
# 6. Save dashboard as sheet + XLSX export with native charts
# ---------------------------------------------------------------------------


class SaveDashboardTests(ApiTestBase):
    AR_COLS = ["القسم", "العنصر / المقياس", "التصنيف / التفاصيل", "القيمة", "النسبة / ملاحظات"]
    EN_COLS = ["Section", "Widget / Metric", "Category / Detail", "Value", "Share / Notes"]

    def test_save_sheet_scope_and_export_with_charts(self) -> None:
        r = self.client.post(
            "/api/dashboards/save-as-sheet",
            json={"scope": "sheet", "sheet_name": ORDERS, "dashboard_sheet_name": "لوحة_الطلبات",
                  "title": "لوحة معلومات الطلبات", "lang": "ar", "slicers": {"المدينة": ["بغداد"]}},
        )
        self.assertEqual(r.status_code, 200, r.text)
        res = r.json()
        self.assertEqual(res["dashboard_sheet_name"], "لوحة_الطلبات")
        self.assertGreater(res["row_count"], 5)
        self.assertEqual(res["widgets_count"], 5)  # KPI block + 4 auto charts
        meta = next(s for s in res["workbook"]["sheets"] if s["name"] == "لوحة_الطلبات")
        self.assertTrue(meta["is_dashboard"])
        self.assertEqual(meta["columns"], self.AR_COLS)
        self.assertEqual(meta["row_count"], res["row_count"])

        # Saving again without replace creates a unique name; with replace overwrites in place
        r2 = self.client.post("/api/dashboards/save-as-sheet", json={"scope": "sheet", "sheet_name": ORDERS, "dashboard_sheet_name": "لوحة_الطلبات"})
        self.assertNotEqual(r2.json()["dashboard_sheet_name"], "لوحة_الطلبات")
        r3 = self.client.post("/api/dashboards/save-as-sheet",
                              json={"scope": "sheet", "sheet_name": ORDERS, "dashboard_sheet_name": "لوحة_الطلبات", "replace_existing": True})
        self.assertEqual(r3.json()["dashboard_sheet_name"], "لوحة_الطلبات")
        self.assertEqual(r3.json()["workbook"]["sheet_count"], 9)

        x = self.client.get(f"/api/export/sheet/xlsx/{quote('لوحة_الطلبات')}")
        self.assertEqual(x.status_code, 200)
        wb = openpyxl.load_workbook(io.BytesIO(x.content))
        ws = wb["لوحة_الطلبات"]
        self.assertEqual(ws["A1"].value, "لوحة معلومات الطلبات")
        self.assertGreaterEqual(len(ws._charts), 4)
        self.assertTrue(ws.sheet_view.rightToLeft)
        wb.close()

    def test_save_cross_sheet_scope_and_full_workbook_export(self) -> None:
        r = self.client.post("/api/dashboards/save-as-sheet", json={"scope": "cross_sheet", "lang": "en", "title": "Workbook Health"})
        self.assertEqual(r.status_code, 200, r.text)
        res = r.json()
        name = res["dashboard_sheet_name"]
        self.assertLessEqual(len(name), 31)
        meta = next(s for s in res["workbook"]["sheets"] if s["name"] == name)
        self.assertTrue(meta["is_dashboard"])
        self.assertEqual(meta["columns"], self.EN_COLS)
        self.assertGreaterEqual(res["widgets_count"], 4)

        specs = [{"id": t, "type": t, "x_col": "المدينة", "y_col": "صافي المبلغ",
                  "series_col": "حالة الطلب" if t == "stacked_bar" else ""} for t in ("bar", "donut", "line", "stacked_bar", "histogram")]
        specs.append({"id": "sc", "type": "scatter", "x_col": "الكمية", "y_col": "صافي المبلغ"})
        long_name = "A very long dashboard name: with/illegal*chars?"
        r2 = self.client.post("/api/dashboards/save-as-sheet",
                              json={"scope": "sheet", "sheet_name": ORDERS, "lang": "en", "chart_specs": specs, "dashboard_sheet_name": long_name})
        self.assertEqual(r2.status_code, 200)
        custom_name = r2.json()["dashboard_sheet_name"]
        self.assertLessEqual(len(custom_name), 31)
        self.assertNotRegex(custom_name, r"[\[\]:\*\?/\\]")

        full = self.client.get("/api/export/workbook")
        self.assertEqual(full.status_code, 200)
        wb = openpyxl.load_workbook(io.BytesIO(full.content))
        self.assertEqual(len(wb.sheetnames), 9)
        self.assertIn(name, wb.sheetnames)
        cross_ws = wb[name]
        self.assertEqual(cross_ws["A1"].value, "Workbook Health")
        self.assertGreaterEqual(len(cross_ws._charts), 3)
        chart_kinds = {type(c).__name__ for c in wb[custom_name]._charts}
        self.assertTrue({"BarChart", "DoughnutChart", "LineChart", "ScatterChart"} <= chart_kinds, chart_kinds)
        self.assertEqual(len(wb[ORDERS]._charts), 0)
        wb.close()

    def test_save_dashboard_errors(self) -> None:
        self.assertEqual(self.client.post("/api/dashboards/save-as-sheet", json={"scope": "sheet"}).status_code, 400)
        self.assertEqual(self.client.post("/api/dashboards/save-as-sheet", json={"scope": "galaxy"}).status_code, 400)
        self.assertEqual(
            self.client.post("/api/dashboards/save-as-sheet", json={"scope": "sheet", "sheet_name": "missing"}).status_code, 404
        )

    def test_dashboard_sheet_survives_undo_snapshot(self) -> None:
        r = self.client.post("/api/dashboards/save-as-sheet", json={"scope": "sheet", "sheet_name": ORDERS, "dashboard_sheet_name": "Dash"})
        self.assertEqual(r.status_code, 200)
        self.client.post("/api/dashboards/save-as-sheet",
                         json={"scope": "sheet", "sheet_name": ORDERS, "dashboard_sheet_name": "Dash", "replace_existing": True})
        u = self.client.post("/api/sheet/Dash/undo").json()
        self.assertTrue(u["undone"])
        self.assertTrue(u["sheet"]["is_dashboard"])


if __name__ == "__main__":
    unittest.main()
