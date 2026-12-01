"""End-to-end tests for SheetStudio URL resolution, workbook store, and FastAPI endpoints."""

from __future__ import annotations

import io
import unittest
from urllib.parse import quote

import openpyxl
from fastapi.testclient import TestClient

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
        # 1) Load 4-sheet demo workbook
        r = self.client.post("/api/workbook/load-demo")
        self.assertEqual(r.status_code, 200)
        wb = r.json()
        self.assertTrue(wb["loaded"])
        self.assertEqual(wb["sheet_count"], 4)
        sheet_names = [s["name"] for s in wb["sheets"]]
        self.assertIn("المبيعات", sheet_names)
        self.assertIn("الموظفين", sheet_names)

        sales = quote("المبيعات")

        # 2) Query with search, filter, sort
        q = self.client.post(
            f"/api/sheet/{sales}/query",
            json={
                "search": "بغداد",
                "filters": [{"column": "الإجمالي", "op": "gte", "value": "2000"}],
                "sort_by": "الإجمالي",
                "sort_dir": "desc",
                "page": 1,
                "page_size": 25,
            },
        )
        self.assertEqual(q.status_code, 200)
        qdata = q.json()
        self.assertGreaterEqual(qdata["filtered_rows"], 3)
        totals_list = [row["values"]["الإجمالي"] for row in qdata["rows"]]
        self.assertEqual(totals_list, sorted(totals_list, reverse=True))
        self.assertIn("الإجمالي", qdata["filtered_totals"])

        # 3) Add row, patch cell, duplicate, delete, undo/redo
        add_r = self.client.post(
            f"/api/sheet/{sales}/rows",
            json={
                "values": {
                    "رقم الفاتورة": "INV-9999",
                    "التاريخ": "2026-04-01",
                    "العميل": "شركة الاختبار",
                    "المدينة": "بغداد",
                    "الفئة": "أجهزة حاسوب",
                    "الكمية": 2,
                    "سعر الوحدة": 1000,
                    "الإجمالي": 2000,
                    "الحالة": "مدفوعة",
                }
            },
        )
        self.assertEqual(add_r.status_code, 200)
        row_id = add_r.json()["row"]["_id"]

        patch_r = self.client.patch(
            f"/api/sheet/{sales}/rows/{row_id}/cell",
            json={"column": "الإجمالي", "value": "2500"},
        )
        self.assertEqual(patch_r.status_code, 200)
        self.assertEqual(patch_r.json()["row"]["values"]["الإجمالي"], 2500)

        dup_r = self.client.post(f"/api/sheet/{sales}/rows/{row_id}/duplicate")
        self.assertEqual(dup_r.status_code, 200)
        dup_id = dup_r.json()["row"]["_id"]

        # 4) Computed formula column
        col_r = self.client.post(
            f"/api/sheet/{sales}/columns",
            json={"name": "بعد الضريبة", "formula": "round([الإجمالي] * 1.15, 2)"},
        )
        self.assertEqual(col_r.status_code, 200)
        self.assertIn("بعد الضريبة", col_r.json()["sheet"]["columns"])

        # 5) Cleaning tools (remove duplicates, find & replace, trim)
        dedupe_r = self.client.post(f"/api/sheet/{sales}/tools/remove-duplicates", json={})
        self.assertEqual(dedupe_r.status_code, 200)
        self.assertEqual(dedupe_r.json()["removed_rows"], 1)

        fr_r = self.client.post(
            f"/api/sheet/{sales}/tools/find-replace",
            json={"find_text": "قيد الانتظار", "replace_text": "معلقة", "column": "الحالة"},
        )
        self.assertEqual(fr_r.status_code, 200)
        self.assertGreaterEqual(fr_r.json()["replaced_cells"], 1)

        # 6) Undo
        undo_r = self.client.post(f"/api/sheet/{sales}/undo")
        self.assertEqual(undo_r.status_code, 200)
        self.assertTrue(undo_r.json()["undone"])

        # 7) Analytics & Pivot
        an_r = self.client.get(f"/api/sheet/{sales}/analytics")
        self.assertEqual(an_r.status_code, 200)
        self.assertGreater(len(an_r.json()["kpis"]), 0)

        pv_r = self.client.post(
            f"/api/sheet/{sales}/pivot",
            json={"group_by": "المدينة", "value_col": "الإجمالي", "agg": "sum"},
        )
        self.assertEqual(pv_r.status_code, 200)
        self.assertGreater(len(pv_r.json()["items"]), 0)

        # 8) Delete row
        del_r = self.client.post(f"/api/sheet/{sales}/rows/delete", json={"row_ids": [row_id, dup_id]})
        self.assertEqual(del_r.status_code, 200)

        # 9) Export sheet (XLSX, CSV, JSON) and full workbook
        for fmt in ("xlsx", "csv", "json"):
            ex = self.client.get(f"/api/export/sheet/{fmt}/{sales}")
            self.assertEqual(ex.status_code, 200)
            self.assertGreater(len(ex.content), 20)

        full_ex = self.client.get("/api/export/workbook")
        self.assertEqual(full_ex.status_code, 200)
        reloaded = openpyxl.load_workbook(io.BytesIO(full_ex.content))
        self.assertEqual(len(reloaded.sheetnames), 4)
        reloaded.close()

        # 10) Create, rename, duplicate, delete sheet
        cs = self.client.post("/api/sheets", json={"name": "اختبار", "columns": ["الاسم", "القيمة"]})
        self.assertEqual(cs.status_code, 200)
        self.assertEqual(cs.json()["sheet_count"], 5)

        rs = self.client.post(f"/api/sheets/{quote('اختبار')}/rename", json={"new_name": "اختبار_معدل"})
        self.assertEqual(rs.status_code, 200)

        ds = self.client.delete(f"/api/sheets/{quote('اختبار_معدل')}")
        self.assertEqual(ds.status_code, 200)
        self.assertEqual(ds.json()["sheet_count"], 4)

    def test_upload_xlsx_with_title_banner(self) -> None:
        # Ensure smart header detection skips a single-cell title banner row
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
        import xml.etree.ElementTree as ET
        from pathlib import Path
        from backend.certs import ensure_localhost_certs

        # Add-in HTML, manifest, and icons must all serve cleanly
        self.assertEqual(self.client.get("/addin").status_code, 200)
        m_resp = self.client.get("/manifest.xml")
        self.assertEqual(m_resp.status_code, 200)
        for icon in ("icon-16.png", "icon-32.png", "icon-80.png"):
            ic = self.client.get(f"/static/assets/{icon}")
            self.assertEqual(ic.status_code, 200)
            self.assertTrue(ic.content.startswith(b"\x89PNG"))

        # Validate manifest XML schema constraints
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

        # Ensure HTTPS cert generator succeeds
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
            "/js/browser_engine.js",
            "/assets/og-banner.png",
            "/addin.html",
        ):
            r = self.client.get(route)
            self.assertEqual(r.status_code, 200, msg=f"Failed route: {route}")


if __name__ == "__main__":
    unittest.main()
