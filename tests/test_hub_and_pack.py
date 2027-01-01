"""Automated tests for 12_gemini_keyword_hub static hub and ORDER Pro Kit v1.0."""

from __future__ import annotations

import json
import re
import unittest
import zipfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
STATIC_DIR = ROOT / "static"
DIST_DIR = ROOT / "dist"
HEALTH_FILE = ROOT / "data" / "health.json"
ZIP_FILE = DIST_DIR / "gumroad_order_pack_v1.0.zip"
XLSX_FILE = DIST_DIR / "_order_pack_stage" / "01_MultiChannel_Order_Consolidator_TH_EN.xlsx"
PDPA_HTML = DIST_DIR / "_order_pack_stage" / "02_Chat_To_Order_PDPA_Tool.html"


class TestGeminiKeywordHub(unittest.TestCase):
    def test_static_pages_exist_and_use_relative_urls(self) -> None:
        pages = [
            STATIC_DIR / "index.html",
            STATIC_DIR / "k" / "order" / "index.html",
            STATIC_DIR / "k" / "profit" / "index.html",
            STATIC_DIR / "k" / "staff" / "index.html",
            STATIC_DIR / "k" / "n8n" / "index.html",
            STATIC_DIR / "k" / "hook" / "index.html",
        ]
        for p in pages:
            self.assertTrue(p.is_file(), f"Missing page: {p}")
            text = p.read_text(encoding="utf-8")
            self.assertIn("IBM+Plex+Sans+Thai", text)
            self.assertIsNone(
                re.search(r'(?:href|src)="/(?!/)', text),
                f"Found root-absolute URL in {p} (breaks GitHub Pages subpath)",
            )
            self.assertIn("ORDER Pro Kit", text)

        css = (STATIC_DIR / "assets" / "styles.css").read_text(encoding="utf-8")
        self.assertIn("IBM Plex Sans Thai", css)
        self.assertIn("#1F4D3A", css)
        self.assertIn("#D9693B", css)

    def test_pdpa_and_zero_hallucination_embedded(self) -> None:
        order_html = (STATIC_DIR / "k" / "order" / "index.html").read_text(encoding="utf-8")
        self.assertIn("PDPA", order_html)
        self.assertIn("ห้ามเดาราคา", order_html)
        self.assertIn('type="application/json" id="prompt-template"', order_html)
        m = re.search(r'<script type="application/json" id="prompt-template">(.*?)</script>', order_html, flags=re.S)
        self.assertIsNotNone(m)
        parsed = json.loads(m.group(1))
        self.assertNotIn("&quot;", parsed)
        self.assertNotIn("&#x27;", parsed)

        pdpa_tool = PDPA_HTML.read_text(encoding="utf-8")
        self.assertIn(r"0[689]\d[- ]?\d{3}[- ]?\d{4}", pdpa_tool)
        self.assertIn(r"tsv.split(/\r?\n/)", pdpa_tool)
        self.assertNotIn("localhost", pdpa_tool.lower())

    def test_order_pack_zip_and_excel_formulas(self) -> None:
        self.assertTrue(ZIP_FILE.is_file(), "ORDER pack ZIP missing")
        with zipfile.ZipFile(ZIP_FILE, "r") as zf:
            names = set(zf.namelist())
            expected = {
                "01_MultiChannel_Order_Consolidator_TH_EN.xlsx",
                "02_Chat_To_Order_PDPA_Tool.html",
                "03_Gemini_Prompts_4_AI_Staff.md",
                "04_QuickStart_Guide_TH.pdf",
            }
            self.assertEqual(names, expected)
            pdf_info = zf.getinfo("04_QuickStart_Guide_TH.pdf")
            self.assertGreater(pdf_info.file_size, 10_000, "PDF seems too small/empty")

        wb = load_workbook(XLSX_FILE, data_only=False)
        self.assertEqual(
            wb.sheetnames,
            ["Dashboard_สรุปกำไร", "Orders_รวมออเดอร์", "SKU_ต้นทุน", "Audit_เช็กซ้ำตกหล่น"],
        )

        ws_dash = wb["Dashboard_สรุปกำไร"]
        self.assertTrue(str(ws_dash["C9"].value).startswith("=SUMIFS("))
        self.assertTrue(str(ws_dash["B9"].value).startswith("=COUNTIFS("))
        self.assertTrue(str(ws_dash["G13"].value).startswith("=SUM("))
        self.assertTrue(str(ws_dash["E5"].value).startswith("=SUM("))

        ws_ord = wb["Orders_รวมออเดอร์"]
        for r in range(3, 27):
            self.assertTrue(str(ws_ord[f"G{r}"].value).startswith("=IFERROR(VLOOKUP("))
            self.assertTrue(str(ws_ord[f"L{r}"].value).startswith("=IF("))
            self.assertIn("ROUND(", str(ws_ord[f"L{r}"].value))
            self.assertTrue(str(ws_ord[f"P{r}"].value).startswith("=IF("))
            self.assertTrue(str(ws_ord[f"R{r}"].value).startswith("=IF("))

        ws_aud = wb["Audit_เช็กซ้ำตกหล่น"]
        self.assertIn("COUNTIF(", str(ws_aud["D3"].value))

    def test_gumroad_listing_assets_exist(self) -> None:
        assets = DIST_DIR / "gumroad_listing_assets"
        for fn in (
            "gumroad_cover_1280x720.png",
            "gumroad_preview_2_1280x720.png",
            "GUMROAD_LISTING_COPY.md",
            "TIKTOK_LAUNCH_PACK_3_POSTS.md",
        ):
            p = assets / fn
            self.assertTrue(p.is_file(), f"Missing asset: {p}")
            self.assertGreater(p.stat().st_size, 500, f"Asset too small: {p}")

    def test_health_contract_v1(self) -> None:
        self.assertTrue(HEALTH_FILE.is_file(), "data/health.json missing")
        data = json.loads(HEALTH_FILE.read_text(encoding="utf-8"))
        self.assertEqual(data["schema_version"], "1.0")
        self.assertIn(data["status"], {"running", "idle", "paused", "error", "planned"})
        self.assertEqual(data["kind"], "ecommerce_studio")
        self.assertEqual(data["project_id"], "12_gemini_keyword_hub")


if __name__ == "__main__":
    unittest.main()
