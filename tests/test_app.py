"""End-to-end tests for SheetStudio URL resolution, workbook store, Smart Operations, and FastAPI endpoints."""

from __future__ import annotations

import io
import unittest
from pathlib import Path
from urllib.parse import quote
import xml.etree.ElementTree as ET

import openpyxl
from fastapi.testclient import TestClient

from backend.certs import ensure_localhost_certs
from backend.excel_fetcher import build_candidate_urls, detect_provider, encode_sharing_url
from backend.main import app


class SheetStudioTests(unittest.TestCase):
    def setUp(self) -> None:
        self.client = TestClient(app)

    def test_url_provider_detection_and_candidates(self) -> None:
        od_url = "https://1drv.ms/x/s!AjExampleShareLink123"
        self.assertEqual(detect_provider(od_url), "onedrive")
        encoded = encode_sharing_url(od_url)
        self.assertTrue(encoded.startswith("u!"))
        self.assertNotIn("=", encoded)
        cands = [u for _, u in build_candidate_urls(od_url)]
        self.assertTrue(any("api.onedrive.com/v1.0/shares/" in u for u in cands))

        sp_url = "https://contoso.sharepoint.com/:x:/s/Finance/EaBcDeFg123?e=XyZ"
        self.assertEqual(detect_provider(sp_url), "sharepoint")
        sp_cands = [u for _, u in build_candidate_urls(sp_url)]
        self.assertTrue(any("download=1" in u for u in sp_cands))

        gs_url = "https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOp/edit#gid=0"
        self.assertEqual(detect_provider(gs_url), "google_sheets")
        gs_cands = [u for _, u in build_candidate_urls(gs_url)]
        self.assertTrue(any("/export?format=xlsx" in u for u in gs_cands))

    def test_full_multisheet_lifecycle(self) -> None:
        # 1) Load 7-sheet enterprise relational demo workbook
        r = self.client.post("/api/workbook/load-demo")
        self.assertEqual(r.status_code, 200)
        wb = r.json()
        self.assertTrue(wb["loaded"])
        self.assertEqual(wb["sheet_count"], 7)
        self.assertGreaterEqual(wb["total_rows"], 260)
        sheet_names = [s["name"] for s in wb["sheets"]]
        self.assertIn("الطلبات", sheet_names)
        self.assertIn("العملاء", sheet_names)
        self.assertIn("كشف البنك للمطابقة", sheet_names)

        orders = quote("الطلبات")

        # 2) Query with search, filter (in_list + between), sort
        q = self.client.post(
            f"/api/sheet/{orders}/query",
            json={
                "search": "",
                "filters": [
                    {"column": "المدينة", "op": "in_list", "value": "بغداد, أربيل"},
                    {"column": "صافي المبلغ", "op": "between", "value": "1000", "value2": "15000"},
                ],
                "filter_logic": "and",
                "sort_by": "صافي المبلغ",
                "sort_dir": "desc",
                "page": 1,
                "page_size": 25,
            },
        )
        self.assertEqual(q.status_code, 200)
        qdata = q.json()
        self.assertGreaterEqual(qdata["filtered_rows"], 5)
        totals_list = [row["values"]["صافي المبلغ"] for row in qdata["rows"]]
        self.assertEqual(totals_list, sorted(totals_list, reverse=True))
        self.assertIn("صافي المبلغ", qdata["filtered_totals"])

        # 3) Add row, patch cell, duplicate, delete, undo/redo
        add_r = self.client.post(
            f"/api/sheet/{orders}/rows",
            json={
                "values": {
                    "رقم الطلب": "ORD-9999",
                    "التاريخ": "2026-06-30",
                    "رمز العميل": "CUST-01",
                    "رمز المنتج": "PRD-101",
                    "مندوب المبيعات": "EMP-03",
                    "المدينة": "بغداد",
                    "الكمية": 2,
                    "سعر الوحدة": 1000,
                    "نسبة الخصم %": 0,
                    "صافي المبلغ": 2000,
                    "حالة الطلب": "مدفوعة",
                }
            },
        )
        self.assertEqual(add_r.status_code, 200)
        row_id = add_r.json()["row"]["_id"]

        patch_r = self.client.patch(
            f"/api/sheet/{orders}/rows/{row_id}/cell",
            json={"column": "صافي المبلغ", "value": "2500"},
        )
        self.assertEqual(patch_r.status_code, 200)
        self.assertEqual(patch_r.json()["row"]["values"]["صافي المبلغ"], 2500)

        dup_r = self.client.post(f"/api/sheet/{orders}/rows/{row_id}/duplicate")
        self.assertEqual(dup_r.status_code, 200)
        dup_id = dup_r.json()["row"]["_id"]

        # 4) Computed formula column
        col_r = self.client.post(
            f"/api/sheet/{orders}/columns",
            json={"name": "بعد الضريبة", "formula": "round([صافي المبلغ] * 1.15, 2)"},
        )
        self.assertEqual(col_r.status_code, 200)
        self.assertIn("بعد الضريبة", col_r.json()["sheet"]["columns"])

        # 5) Cleaning tools (remove duplicates, find & replace)
        dedupe_r = self.client.post(f"/api/sheet/{orders}/tools/remove-duplicates", json={})
        self.assertEqual(dedupe_r.status_code, 200)
        self.assertEqual(dedupe_r.json()["removed_rows"], 1)

        fr_r = self.client.post(
            f"/api/sheet/{orders}/tools/find-replace",
            json={"find_text": "قيد الانتظار", "replace_text": "معلقة", "column": "حالة الطلب"},
        )
        self.assertEqual(fr_r.status_code, 200)
        self.assertGreaterEqual(fr_r.json()["replaced_cells"], 1)

        # 6) Undo
        undo_r = self.client.post(f"/api/sheet/{orders}/undo")
        self.assertEqual(undo_r.status_code, 200)
        self.assertTrue(undo_r.json()["undone"])

        # 7) Analytics & Pivot
        an_r = self.client.get(f"/api/sheet/{orders}/analytics")
        self.assertEqual(an_r.status_code, 200)
        self.assertGreater(len(an_r.json()["kpis"]), 0)

        pv_r = self.client.post(
            f"/api/sheet/{orders}/pivot",
            json={"group_by": "المدينة", "value_col": "صافي المبلغ", "agg": "sum"},
        )
        self.assertEqual(pv_r.status_code, 200)
        self.assertGreater(len(pv_r.json()["items"]), 0)

        # 8) Delete row & export
        del_r = self.client.post(f"/api/sheet/{orders}/rows/delete", json={"row_ids": [row_id, dup_id]})
        self.assertEqual(del_r.status_code, 200)

        for fmt in ("xlsx", "csv", "json"):
            ex = self.client.get(f"/api/export/sheet/{fmt}/{orders}")
            self.assertEqual(ex.status_code, 200)
            self.assertGreater(len(ex.content), 20)

        full_ex = self.client.get("/api/export/workbook")
        self.assertEqual(full_ex.status_code, 200)
        reloaded = openpyxl.load_workbook(io.BytesIO(full_ex.content))
        self.assertEqual(len(reloaded.sheetnames), 7)
        reloaded.close()

    def test_smart_lookup_filter_compare_rollup_and_transform(self) -> None:
        self.client.post("/api/workbook/load-demo")
        orders = quote("الطلبات")
        customers = quote("العملاء")

        # 1) Smart Lookup into a new sheet (الطلبات + العملاء)
        lk = self.client.post(
            f"/api/sheet/{orders}/smart/lookup",
            json={
                "source_key": "رمز العميل",
                "target_sheet": "العملاء",
                "target_key": "رمز العميل",
                "pull_columns": ["اسم العميل", "تصنيف العميل", "رقم الهاتف"],
                "not_found_value": "غير موجود",
                "mode": "new_sheet",
                "new_sheet_name": "الطلبات_المدمجة",
            },
        )
        self.assertEqual(lk.status_code, 200)
        lk_data = lk.json()
        self.assertEqual(lk_data["target_sheet_name"], "الطلبات_المدمجة")
        self.assertEqual(lk_data["matched_rows"], 80)
        self.assertEqual(lk_data["unmatched_rows"], 0)

        # 2) Extract Filtered Sheet with OR logic
        fs = self.client.post(
            f"/api/sheet/{orders}/smart/filter-to-sheet",
            json={
                "filters": [
                    {"column": "حالة الطلب", "op": "equals", "value": "متأخرة"},
                    {"column": "حالة الطلب", "op": "equals", "value": "ملغاة"},
                ],
                "filter_logic": "or",
                "sort_by": "صافي المبلغ",
                "sort_dir": "desc",
                "new_sheet_name": "الطلبات_الحرجة",
            },
        )
        self.assertEqual(fs.status_code, 200)
        self.assertGreaterEqual(fs.json()["extracted_rows"], 10)

        # 3) Cross-Sheet Bank Reconciliation (الطلبات vs كشف البنك للمطابقة)
        cmp_r = self.client.post(
            "/api/smart/compare-sheets",
            json={
                "sheet_a": "الطلبات",
                "key_a": "رقم الطلب",
                "val_a": "صافي المبلغ",
                "sheet_b": "كشف البنك للمطابقة",
                "key_b": "رقم الطلب",
                "val_b": "المبلغ بالبنك",
                "only_differences": True,
                "new_sheet_name": "فروقات_البنك",
            },
        )
        self.assertEqual(cmp_r.status_code, 200)
        cdata = cmp_r.json()
        self.assertEqual(cdata["mismatches"], 4)
        self.assertEqual(cdata["only_in_b"], 2)
        self.assertGreaterEqual(cdata["only_in_a"], 3)

        # 4) Conditional Rollup (SUMIFS: paid revenue per customer)
        ru = self.client.post(
            f"/api/sheet/{customers}/smart/rollup",
            json={
                "source_key": "رمز العميل",
                "detail_sheet": "الطلبات",
                "detail_key": "رمز العميل",
                "agg": "sum",
                "value_col": "صافي المبلغ",
                "condition_col": "حالة الطلب",
                "condition_op": "equals",
                "condition_val": "مدفوعة",
                "result_col_name": "إجمالي المدفوع",
                "mode": "new_sheet",
                "new_sheet_name": "ملخص_العملاء",
            },
        )
        self.assertEqual(ru.status_code, 200)
        self.assertEqual(ru.json()["result_column"], "إجمالي المدفوع")

        # 5) Transform Columns (Split & Combine)
        sp = self.client.post(
            f"/api/sheet/{customers}/smart/transform",
            json={"action": "split", "column": "رمز العميل", "delimiter": "-"},
        )
        self.assertEqual(sp.status_code, 200)
        self.assertEqual(len(sp.json()["added_columns"]), 2)

        cb = self.client.post(
            f"/api/sheet/{customers}/smart/transform",
            json={"action": "combine", "columns": ["المدينة", "القطاع"], "separator": " — ", "new_column_name": "المدينة والقطاع"},
        )
        self.assertEqual(cb.status_code, 200)
        self.assertEqual(cb.json()["added_columns"], ["المدينة والقطاع"])

        # 6) New Smart Tools: Append/Stack Sheets, Split Sheet by Column, Conditional IF/IFS Rules
        ap = self.client.post(
            "/api/smart/append-sheets",
            json={
                "sheet_names": ["الطلبات", "الطلبات_الحرجة"],
                "include_source_col": True,
                "align_mode": "union",
                "new_sheet_name": "الطلبات_الموحدة",
            },
        )
        self.assertEqual(ap.status_code, 200)
        self.assertEqual(ap.json()["merged_sheets_count"], 2)
        self.assertGreater(ap.json()["total_rows"], 80)

        sp_sh = self.client.post(
            f"/api/sheet/{orders}/smart/split-sheet",
            json={"group_col": "حالة الطلب", "max_sheets": 10, "prefix": "حالة"},
        )
        self.assertEqual(sp_sh.status_code, 200)
        self.assertGreaterEqual(sp_sh.json()["total_created"], 2)

        cr = self.client.post(
            f"/api/sheet/{orders}/smart/conditional-rules",
            json={
                "result_col_name": "أولوية الطلب",
                "rules": [
                    {"column": "صافي المبلغ", "op": "gte", "value": "5000", "label": "VIP"},
                    {"column": "حالة الطلب", "op": "equals", "value": "متأخرة", "label": "متابعة عاجلة"},
                ],
                "default_value": "عادي",
                "mode": "in_place",
            },
        )
        self.assertEqual(cr.status_code, 200)
        self.assertEqual(cr.json()["result_column"], "أولوية الطلب")
        self.assertGreater(cr.json()["matched_rows"], 0)

    def test_upload_xlsx_with_title_banner(self) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Report"
        ws.append(["Quarterly Sales Report 2026"])
        ws.append([])
        ws.append(["Item", "Qty", "Price"])
        ws.append(["Laptop", 3, 900])
        ws.append(["Monitor", 5, 250])
        buf = io.BytesIO()
        wb.save(buf)

        resp = self.client.post(
            "/api/workbook/upload",
            files={
                "file": (
                    "report.xlsx",
                    buf.getvalue(),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            },
        )
        self.assertEqual(resp.status_code, 200)
        sheet = resp.json()["sheets"][0]
        self.assertEqual(sheet["columns"], ["Item", "Qty", "Price"])
        self.assertEqual(sheet["row_count"], 2)

    def test_office_addin_endpoints_and_manifest(self) -> None:
        self.assertEqual(self.client.get("/addin").status_code, 200)
        m_resp = self.client.get("/manifest.xml")
        self.assertEqual(m_resp.status_code, 200)
        for icon in ("icon-16.png", "icon-32.png", "icon-80.png"):
            ic = self.client.get(f"/static/assets/{icon}")
            self.assertEqual(ic.status_code, 200)
            self.assertTrue(ic.content.startswith(b"\x89PNG"))

        root = ET.fromstring(m_resp.content)
        ns = {
            "o": "http://schemas.microsoft.com/office/appforoffice/1.1",
            "bt": "http://schemas.microsoft.com/office/officeappbasictypes/1.0",
        }
        self.assertIsNotNone(root.find("o:Id", ns))
        src = root.find("o:DefaultSettings/o:SourceLocation", ns)
        self.assertIsNotNone(src)
        self.assertTrue(src.attrib["DefaultValue"].startswith("https://"))
        for s in root.findall(".//bt:ShortStrings/bt:String", ns):
            self.assertLessEqual(len(s.attrib["DefaultValue"]), 32)

        cert_dir = Path(__file__).resolve().parent.parent / "certs"
        c, k = ensure_localhost_certs(cert_dir)
        self.assertTrue(c.exists() and k.exists())

    def test_seo_pwa_and_relative_static_routes(self) -> None:
        for route in (
            "/site.webmanifest",
            "/robots.txt",
            "/sitemap.xml",
            "/SheetStudio_Cloud_Manifest.xml",
            "/css/styles.css",
            "/js/demo_data.js",
            "/js/templates_data.js",
            "/js/browser_engine.js",
            "/assets/og-banner.png",
            "/addin.html",
        ):
            r = self.client.get(route)
            self.assertEqual(r.status_code, 200, msg=f"Failed route: {route}")

    def test_blank_templates_catalog_load_and_export(self) -> None:
        # 1) List templates in Arabic & English
        ar_list = self.client.get("/api/templates?lang=ar")
        self.assertEqual(ar_list.status_code, 200)
        items_ar = ar_list.json()["items"]
        self.assertEqual(len(items_ar), 8)
        ids = {t["id"] for t in items_ar}
        self.assertIn("personal_budget", ids)
        self.assertIn("sales_crm", ids)
        self.assertIn("inventory_store", ids)
        self.assertIn("hr_payroll", ids)

        en_list = self.client.get("/api/templates?lang=en")
        self.assertEqual(en_list.status_code, 200)
        items_en = en_list.json()["items"]
        self.assertEqual(len(items_en), 8)
        self.assertEqual(items_en[0]["title"], "Personal Expense & Budget Tracker")

        # 2) Load zero-data Personal Budget template (Arabic)
        ld = self.client.post("/api/workbook/load-template", json={"template_id": "personal_budget", "lang": "ar"})
        self.assertEqual(ld.status_code, 200)
        wb_meta = ld.json()
        self.assertEqual(wb_meta["provider"], "template")
        self.assertEqual(wb_meta["sheet_count"], 4)
        self.assertEqual(wb_meta["total_rows"], 0)
        first_sh = wb_meta["sheets"][0]
        self.assertEqual(first_sh["name"], "المصاريف اليومية")
        self.assertEqual(first_sh["row_count"], 0)
        self.assertIn("المبلغ", first_sh["columns"])

        # Analytics & Pivot on a 0-row template must not error
        enc_sh = quote("المصاريف اليومية")
        self.assertEqual(self.client.get(f"/api/sheet/{enc_sh}/analytics").status_code, 200)
        self.assertEqual(
            self.client.post(f"/api/sheet/{enc_sh}/pivot", json={"group_by": "التصنيف", "agg": "count"}).status_code,
            200,
        )

        # Adding a record to the blank template works seamlessly
        add_r = self.client.post(
            f"/api/sheet/{enc_sh}/rows",
            json={"values": {"التاريخ": "2026-04-01", "البند / الوصف": "فواكه وخضار", "التصنيف": "طعام", "المبلغ": 25000}},
        )
        self.assertEqual(add_r.status_code, 200)
        self.assertEqual(add_r.json()["workbook"]["total_rows"], 1)

        # 3) Export blank template .xlsx directly (0 data rows, headers intact, RTL enabled for ar)
        ex_ar = self.client.get("/api/export/template/sales_crm?lang=ar")
        self.assertEqual(ex_ar.status_code, 200)
        wb_xlsx = openpyxl.load_workbook(io.BytesIO(ex_ar.content))
        self.assertEqual(len(wb_xlsx.sheetnames), 4)
        ws0 = wb_xlsx[wb_xlsx.sheetnames[0]]
        self.assertTrue(ws0.views.sheetView[0].rightToLeft)
        self.assertEqual(ws0.max_row, 1)
        self.assertEqual(ws0.cell(1, 1).value, "رقم الفاتورة")
        wb_xlsx.close()

        # Unknown template returns 404
        self.assertEqual(self.client.get("/api/export/template/nonexistent").status_code, 404)

    def test_bulk_paste_rows_with_new_columns_and_undo(self) -> None:
        self.client.post("/api/workbook/load-template", json={"template_id": "personal_budget", "lang": "ar"})
        enc_sh = quote("المصاريف اليومية")

        paste_r = self.client.post(
            f"/api/sheet/{enc_sh}/paste",
            json={
                "new_columns": ["رقم الوصل", "المورد"],
                "rows": [
                    {
                        "التاريخ": "2026-05-01",
                        "البند / الوصف": "قرطاسية مكتب",
                        "التصنيف": "عمل",
                        "المبلغ": "45000",
                        "رقم الوصل": "REC-101",
                        "المورد": "مكتبة النهضة",
                    },
                    {
                        "التاريخ": "2026-05-02",
                        "البند / الوصف": "اشتراك إنترنت",
                        "التصنيف": "فواتير",
                        "المبلغ": "35000",
                        "رقم الوصل": "REC-102",
                        "المورد": "فايبر نت",
                    },
                ],
                "replace_existing": False,
            },
        )
        self.assertEqual(paste_r.status_code, 200)
        pdata = paste_r.json()
        self.assertEqual(pdata["added_rows"], 2)
        self.assertEqual(pdata["added_columns"], ["رقم الوصل", "المورد"])
        self.assertIn("رقم الوصل", pdata["sheet"]["columns"])
        self.assertEqual(pdata["sheet"]["row_count"], 2)

        q = self.client.post(f"/api/sheet/{enc_sh}/query", json={"page": 1, "page_size": 10}).json()
        self.assertEqual(q["rows"][0]["values"]["المبلغ"], 45000)
        self.assertEqual(q["rows"][0]["values"]["المورد"], "مكتبة النهضة")

        # Single Undo reverts both the 2 pasted rows AND the 2 newly added columns
        undo_r = self.client.post(f"/api/sheet/{enc_sh}/undo")
        self.assertEqual(undo_r.status_code, 200)
        self.assertEqual(undo_r.json()["sheet"]["row_count"], 0)
        self.assertNotIn("رقم الوصل", undo_r.json()["sheet"]["columns"])


if __name__ == "__main__":
    unittest.main()
