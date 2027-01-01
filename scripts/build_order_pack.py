"""Build Digital Product #1: ORDER Pro Kit v1.0 (dist/gumroad_order_pack_v1.0.zip)
plus Gumroad listing copy, 1280x720 cover PNGs, and 3 TikTok launch scripts.

100% deterministic Python (openpyxl real formulas + offline HTML PDPA scrubber + Edge PDF/PNG).
"""

from __future__ import annotations

import os
import subprocess
import tempfile
import zipfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
DIST_DIR = ROOT / "dist"
PACK_STAGE = DIST_DIR / "_order_pack_stage"
ASSETS_DIR = DIST_DIR / "gumroad_listing_assets"
ZIP_PATH = DIST_DIR / "gumroad_order_pack_v1.0.zip"

PRIMARY_HEX = "1F4D3A"
PRIMARY_DEEP_HEX = "153628"
SOFT_HEX = "E3EDE7"
ACCENT_HEX = "D9693B"
WARN_BG_HEX = "FDF0E7"
ZEBRA_HEX = "F6F9F7"
BORDER_HEX = "CBD8D0"

FONT_NAME = "IBM Plex Sans Thai"

THIN_SIDE = Side(style="thin", color=BORDER_HEX)
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def find_edge() -> str:
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    raise FileNotFoundError("No Chromium/Edge executable found for PDF/PNG rendering.")


def build_excel(out_path: Path) -> None:
    wb = Workbook()

    # Sheet order: Dashboard, Orders, SKU_Cost, Audit
    ws_dash = wb.active
    ws_dash.title = "Dashboard_สรุปกำไร"
    ws_ord = wb.create_sheet("Orders_รวมออเดอร์")
    ws_sku = wb.create_sheet("SKU_ต้นทุน")
    ws_aud = wb.create_sheet("Audit_เช็กซ้ำตกหล่น")

    for ws in (ws_dash, ws_ord, ws_sku, ws_aud):
        ws.views.sheetView[0].showGridLines = True

    fill_primary = PatternFill("solid", fgColor=PRIMARY_HEX)
    fill_deep = PatternFill("solid", fgColor=PRIMARY_DEEP_HEX)
    fill_soft = PatternFill("solid", fgColor=SOFT_HEX)
    fill_accent = PatternFill("solid", fgColor=ACCENT_HEX)
    fill_warn = PatternFill("solid", fgColor=WARN_BG_HEX)
    fill_zebra = PatternFill("solid", fgColor=ZEBRA_HEX)

    f_title = Font(name=FONT_NAME, size=15, bold=True, color="FFFFFF")
    f_sub = Font(name=FONT_NAME, size=10, color="D6E8DF")
    f_hdr = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
    f_sec = Font(name=FONT_NAME, size=11, bold=True, color=PRIMARY_DEEP_HEX)
    f_body = Font(name=FONT_NAME, size=10, color="16231D")
    f_bold = Font(name=FONT_NAME, size=10, bold=True, color=PRIMARY_DEEP_HEX)
    f_kpi = Font(name=FONT_NAME, size=16, bold=True, color=PRIMARY_DEEP_HEX)
    f_kpi_lbl = Font(name=FONT_NAME, size=9, bold=True, color="45594F")

    # ------------------------------------------------------------------
    # Sheet 3: SKU_ต้นทุน (Master Data & Platform GP %)
    # ------------------------------------------------------------------
    ws_sku.merge_cells("A1:E1")
    ws_sku["A1"] = "ฐานข้อมูลสินค้า & ต้นทุนจริง (แก้เฉพาะหน้านี้ แล้วทุกชีตจะคำนวณตามอัตโนมัติ)"
    ws_sku["A1"].font = f_title
    ws_sku["A1"].fill = fill_primary
    ws_sku["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sku.row_dimensions[1].height = 30

    sku_headers = ["SKU", "Product_Name", "Unit_Price_THB", "Unit_COGS_THB", "Margin_Check%"]
    for idx, h in enumerate(sku_headers, start=1):
        c = ws_sku.cell(row=2, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_deep
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = CELL_BORDER
    ws_sku.row_dimensions[2].height = 24

    skus = [
        ("CK-001", "คุกกี้เนยสดกระปุก 250g", 180, 68),
        ("CK-002", "คุกกี้ช็อกชิพดาร์ก 250g", 195, 76),
        ("BR-001", "บราวนี่หน้าฟิล์มกล่อง 6 ชิ้น", 150, 58),
        ("BR-002", "บราวนี่มินิเซ็ต 12 ชิ้น", 260, 102),
        ("CF-001", "กาแฟดริปซองคั่วกลาง (5 ซอง)", 140, 52),
        ("CF-002", "กาแฟสกัดเย็นขวด 500ml", 165, 60),
        ("GS-001", "เซ็ตของขวัญเบเกอรีกล่องใหญ่", 490, 205),
        ("PK-001", "ถุงผ้าแคนวาสพิมพ์ลายร้าน", 120, 48),
    ]
    for i, (code, name, price, cogs) in enumerate(skus, start=3):
        vals = [code, name, price, cogs, f"=IFERROR((C{i}-D{i})/C{i},0)"]
        for j, v in enumerate(vals, start=1):
            c = ws_sku.cell(row=i, column=j, value=v)
            c.font = f_body
            c.border = CELL_BORDER
            if i % 2 == 0:
                c.fill = fill_zebra
            if j in (3, 4):
                c.number_format = "#,##0.00"
            elif j == 5:
                c.number_format = "0.0%"

    # Channel GP table in G2:I6
    ws_sku.merge_cells("G1:I1")
    ws_sku["G1"] = "ค่าธรรมเนียมแพลตฟอร์ม (GP %)"
    ws_sku["G1"].font = f_title
    ws_sku["G1"].fill = fill_accent
    ws_sku["G1"].alignment = Alignment(horizontal="center", vertical="center")
    for idx, h in enumerate(["Channel", "GP_Fee_Rate", "Note"], start=7):
        c = ws_sku.cell(row=2, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_deep
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = CELL_BORDER

    channels = [
        ("Shopee", 0.115, "ตัวอย่างค่า GP + ธุรกรรม — เช็ก Seller Centre"),
        ("TikTok Shop", 0.095, "ตัวอย่างค่าคอมมิชชัน + ชำระเงิน"),
        ("LINE OA", 0.00, "โอนตรงไม่เสีย GP"),
        ("Facebook", 0.00, "โอนตรงไม่เสีย GP"),
    ]
    for i, (ch, rate, note) in enumerate(channels, start=3):
        ws_sku.cell(row=i, column=7, value=ch).font = f_bold
        r_cell = ws_sku.cell(row=i, column=8, value=rate)
        r_cell.font = f_body
        r_cell.number_format = "0.0%"
        ws_sku.cell(row=i, column=9, value=note).font = f_body
        for j in (7, 8, 9):
            ws_sku.cell(row=i, column=j).border = CELL_BORDER

    # ------------------------------------------------------------------
    # Sheet 2: Orders_รวมออเดอร์ (24 realistic sample orders + formulas)
    # ------------------------------------------------------------------
    ws_ord.merge_cells("A1:R1")
    ws_ord["A1"] = "ตารางรวมออเดอร์ 4 ช่องทาง (Shopee / TikTok Shop / LINE OA / Facebook) — สูตรอัตโนมัติทุกแถว"
    ws_ord["A1"].font = f_title
    ws_ord["A1"].fill = fill_primary
    ws_ord["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_ord.row_dimensions[1].height = 30

    ord_headers = [
        "Order_ID", "Order_Date", "Channel", "Customer_Code", "Phone_Masked",
        "SKU", "Product_Name", "Qty", "Unit_Price", "Discount_THB",
        "Gross_Sales", "Platform_Fee", "Seller_Ship_THB", "Unit_COGS",
        "Total_COGS", "Net_Profit", "Payment_Status", "Polite_FollowUp_TH"
    ]
    for idx, h in enumerate(ord_headers, start=1):
        c = ws_ord.cell(row=2, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_deep
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER
    ws_ord.row_dimensions[2].height = 28

    sample_orders = [
        ("ORD-2701-001", "2027-01-01", "Shopee", "CUST-001", "080-000-0001", "CK-001", 2, 0, 22, "โอนแล้ว"),
        ("ORD-2701-002", "2027-01-01", "TikTok Shop", "CUST-002", "080-000-0002", "BR-001", 3, 20, 20, "โอนแล้ว"),
        ("ORD-2701-003", "2027-01-01", "LINE OA", "CUST-003", "080-000-0003", "GS-001", 1, 0, 40, "รอโอน"),
        ("ORD-2701-004", "2027-01-01", "Facebook", "CUST-004", "080-000-0004", "CF-001", 2, 10, 35, "โอนแล้ว"),
        ("ORD-2701-005", "2027-01-01", "Shopee", "CUST-005", "080-000-0005", "BR-002", 1, 15, 22, "โอนแล้ว"),
        ("ORD-2701-006", "2027-01-01", "TikTok Shop", "CUST-006", "080-000-0006", "CK-002", 2, 0, 20, "โอนแล้ว"),
        ("ORD-2701-007", "2027-01-02", "LINE OA", "CUST-007", "080-000-0007", "CK-001", 3, 30, 35, "โอนแล้ว"),
        ("ORD-2701-008", "2027-01-02", "Shopee", "CUST-008", "080-000-0008", "PK-001", 1, 45, 22, "โอนแล้ว"),
        ("ORD-2701-009", "2027-01-02", "Facebook", "CUST-009", "080-000-0009", "CF-002", 2, 0, 38, "รอโอน"),
        ("ORD-2701-010", "2027-01-02", "TikTok Shop", "CUST-010", "080-000-0010", "GS-001", 1, 25, 25, "โอนแล้ว"),
        ("ORD-2701-011", "2027-01-02", "Shopee", "CUST-011", "080-000-0011", "CF-001", 3, 0, 22, "ยกเลิก"),
        ("ORD-2701-012", "2027-01-02", "LINE OA", "CUST-012", "080-000-0012", "BR-002", 2, 20, 35, "โอนแล้ว"),
        ("ORD-2701-013", "2027-01-03", "TikTok Shop", "CUST-013", "080-000-0013", "CK-001", 2, 10, 20, "โอนแล้ว"),
        ("ORD-2701-014", "2027-01-03", "Facebook", "CUST-014", "080-000-0014", "GS-001", 1, 0, 40, "โอนแล้ว"),
        ("ORD-2701-015", "2027-01-03", "Shopee", "CUST-015", "080-000-0015", "CK-002", 1, 0, 22, "โอนแล้ว"),
        ("ORD-2701-016", "2027-01-03", "LINE OA", "CUST-016", "080-000-0016", "BR-001", 4, 40, 35, "รอโอน"),
        ("ORD-2701-017", "2027-01-03", "TikTok Shop", "CUST-017", "080-000-0017", "CF-002", 2, 0, 22, "โอนแล้ว"),
        ("ORD-2701-018", "2027-01-04", "Facebook", "CUST-018", "080-000-0018", "PK-001", 3, 15, 35, "โอนแล้ว"),
        ("ORD-2701-019", "2027-01-04", "Shopee", "CUST-019", "080-000-0019", "GS-001", 1, 0, 25, "โอนแล้ว"),
        ("ORD-2701-020", "2027-01-04", "LINE OA", "CUST-020", "080-000-0020", "CF-001", 2, 0, 35, "โอนแล้ว"),
        ("ORD-2701-021", "2027-01-04", "TikTok Shop", "CUST-021", "080-000-0021", "BR-002", 1, 0, 22, "รอโอน"),
        ("ORD-2701-022", "2027-01-05", "Shopee", "CUST-022", "080-000-0022", "BR-001", 2, 0, 22, "โอนแล้ว"),
        ("ORD-2701-023", "2027-01-05", "Facebook", "CUST-023", "080-000-0023", "CK-002", 2, 15, 35, "โอนแล้ว"),
        ("ORD-2701-024", "2027-01-05", "LINE OA", "CUST-024", "080-000-0024", "CK-001", 1, 0, 35, "ยกเลิก"),
    ]

    for idx, row in enumerate(sample_orders, start=3):
        oid, odate, ch, cust, phone, sku, qty, disc, ship, status = row
        ws_ord.cell(row=idx, column=1, value=oid)
        ws_ord.cell(row=idx, column=2, value=odate)
        ws_ord.cell(row=idx, column=3, value=ch)
        ws_ord.cell(row=idx, column=4, value=cust)
        ws_ord.cell(row=idx, column=5, value=phone)
        ws_ord.cell(row=idx, column=6, value=sku)
        ws_ord.cell(row=idx, column=7, value=f"=IFERROR(VLOOKUP(F{idx},SKU_ต้นทุน!$A$3:$D$20,2,FALSE),\"-\")")
        ws_ord.cell(row=idx, column=8, value=qty)
        ws_ord.cell(row=idx, column=9, value=f"=IFERROR(VLOOKUP(F{idx},SKU_ต้นทุน!$A$3:$D$20,3,FALSE),0)")
        ws_ord.cell(row=idx, column=10, value=disc)
        ws_ord.cell(row=idx, column=11, value=f"=MAX(0,H{idx}*I{idx}-J{idx})")
        ws_ord.cell(row=idx, column=12, value=f"=IF(Q{idx}=\"ยกเลิก\",0,ROUND(K{idx}*IFERROR(VLOOKUP(C{idx},SKU_ต้นทุน!$G$3:$H$10,2,FALSE),0),2))")
        ws_ord.cell(row=idx, column=13, value=ship)
        ws_ord.cell(row=idx, column=14, value=f"=IFERROR(VLOOKUP(F{idx},SKU_ต้นทุน!$A$3:$D$20,4,FALSE),0)")
        ws_ord.cell(row=idx, column=15, value=f"=IF(Q{idx}=\"ยกเลิก\",0,H{idx}*N{idx})")
        ws_ord.cell(row=idx, column=16, value=f"=IF(Q{idx}=\"ยกเลิก\",0,K{idx}-L{idx}-M{idx}-O{idx})")
        ws_ord.cell(row=idx, column=17, value=status)
        ws_ord.cell(
            row=idx,
            column=18,
            value=(
                f"=IF(Q{idx}=\"รอโอน\","
                f"\"สวัสดีค่ะ ขออนุญาตแจ้งยอดออเดอร์ \"&A{idx}&\" (\"&G{idx}&\" x\"&H{idx}&\") "
                f"ยอดรวม \"&TEXT(K{idx},\"#,##0.00\")&\" บาท หากโอนแล้วแจ้งสลิปได้เลยนะคะ ขอบคุณมากค่ะ\",\"-\")"
            ),
        )
        for col in range(1, 19):
            c = ws_ord.cell(row=idx, column=col)
            c.font = f_body
            c.border = CELL_BORDER
            if status == "ยกเลิก":
                c.fill = PatternFill("solid", fgColor="EFEFEF")
            elif status == "รอโอน" and col == 17:
                c.fill = fill_warn
            elif idx % 2 == 0:
                c.fill = fill_zebra
            if col in (9, 10, 11, 12, 13, 14, 15, 16):
                c.number_format = "#,##0.00"
            elif col == 8:
                c.number_format = "#,##0"

    dv_status = DataValidation(type="list", formula1='"โอนแล้ว,รอโอน,ยกเลิก"', allow_blank=False)
    dv_ch = DataValidation(type="list", formula1='"Shopee,TikTok Shop,LINE OA,Facebook"', allow_blank=False)
    ws_ord.add_data_validation(dv_status)
    ws_ord.add_data_validation(dv_ch)
    dv_status.add("Q3:Q500")
    dv_ch.add("C3:C500")

    # ------------------------------------------------------------------
    # Sheet 1: Dashboard_สรุปกำไร (100% Formulas)
    # ------------------------------------------------------------------
    ws_dash.merge_cells("A1:H1")
    ws_dash["A1"] = "PromptCraft TH — แดชบอร์ดสรุปออเดอร์ & กำไรสุทธิจริง (ORDER Pro Kit v1.0)"
    ws_dash["A1"].font = f_title
    ws_dash["A1"].fill = fill_primary
    ws_dash["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[1].height = 34

    ws_dash.merge_cells("A2:H2")
    ws_dash["A2"] = "ทุกตัวเลขผูกสูตรอัตโนมัติจากชีต Orders_รวมออเดอร์ และ SKU_ต้นทุน (ไม่มีการกรอกยอดรวมเอง)"
    ws_dash["A2"].font = f_sub
    ws_dash["A2"].fill = fill_deep
    ws_dash["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[2].height = 22

    kpis = [
        ("A", "B", "ออเดอร์ทั้งหมด (ไม่รวมยกเลิก)", '=COUNTIFS(Orders_รวมออเดอร์!Q3:Q500,"<>ยกเลิก",Orders_รวมออเดอร์!A3:A500,"<>")', "#,##0"),
        ("C", "D", "ยอดขายรวมสุทธิ (THB)", '=SUMIFS(Orders_รวมออเดอร์!K3:K500,Orders_รวมออเดอร์!Q3:Q500,"<>ยกเลิก")', "#,##0.00"),
        ("E", "F", "กำไรสุทธิจริงหลังหัก GP (THB)", '=SUM(Orders_รวมออเดอร์!P3:P500)', "#,##0.00"),
        ("G", "H", "Net Margin รวม (%)", '=IFERROR(E5/C5,0)', "0.0%"),
    ]
    ws_dash.row_dimensions[4].height = 20
    ws_dash.row_dimensions[5].height = 32
    for c1, c2, lbl, formula, numfmt in kpis:
        ws_dash.merge_cells(f"{c1}4:{c2}4")
        ws_dash.merge_cells(f"{c1}5:{c2}5")
        lc = ws_dash[f"{c1}4"]
        vc = ws_dash[f"{c1}5"]
        lc.value = lbl
        lc.font = f_kpi_lbl
        lc.fill = fill_soft
        lc.alignment = Alignment(horizontal="center", vertical="center")
        vc.value = formula
        vc.font = f_kpi
        vc.fill = fill_soft
        vc.number_format = numfmt
        vc.alignment = Alignment(horizontal="center", vertical="center")
        for r in (4, 5):
            for col_let in (c1, c2):
                ws_dash[f"{col_let}{r}"].border = CELL_BORDER

    ws_dash["A7"] = "สรุปประสิทธิภาพแยกตามช่องทางขาย"
    ws_dash["A7"].font = f_sec
    ws_dash.row_dimensions[7].height = 24

    ch_headers = ["ช่องทาง", "จำนวนออเดอร์", "ยอดขายรวม", "ค่า GP", "ค่าส่งร้านออก", "ต้นทุนสินค้า", "กำไรสุทธิจริง", "Margin %"]
    for idx, h in enumerate(ch_headers, start=1):
        c = ws_dash.cell(row=8, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_deep
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = CELL_BORDER
    ws_dash.row_dimensions[8].height = 24

    for i, ch_name in enumerate(["Shopee", "TikTok Shop", "LINE OA", "Facebook"], start=9):
        ws_dash.cell(row=i, column=1, value=ch_name).font = f_bold
        ws_dash.cell(row=i, column=2, value=f'=COUNTIFS(Orders_รวมออเดอร์!$C$3:$C$500,A{i},Orders_รวมออเดอร์!$Q$3:$Q$500,"<>ยกเลิก")').number_format = "#,##0"
        ws_dash.cell(row=i, column=3, value=f'=SUMIFS(Orders_รวมออเดอร์!$K$3:$K$500,Orders_รวมออเดอร์!$C$3:$C$500,A{i},Orders_รวมออเดอร์!$Q$3:$Q$500,"<>ยกเลิก")').number_format = "#,##0.00"
        ws_dash.cell(row=i, column=4, value=f'=SUMIFS(Orders_รวมออเดอร์!$L$3:$L$500,Orders_รวมออเดอร์!$C$3:$C$500,A{i},Orders_รวมออเดอร์!$Q$3:$Q$500,"<>ยกเลิก")').number_format = "#,##0.00"
        ws_dash.cell(row=i, column=5, value=f'=SUMIFS(Orders_รวมออเดอร์!$M$3:$M$500,Orders_รวมออเดอร์!$C$3:$C$500,A{i},Orders_รวมออเดอร์!$Q$3:$Q$500,"<>ยกเลิก")').number_format = "#,##0.00"
        ws_dash.cell(row=i, column=6, value=f'=SUMIFS(Orders_รวมออเดอร์!$O$3:$O$500,Orders_รวมออเดอร์!$C$3:$C$500,A{i},Orders_รวมออเดอร์!$Q$3:$Q$500,"<>ยกเลิก")').number_format = "#,##0.00"
        ws_dash.cell(row=i, column=7, value=f'=SUMIFS(Orders_รวมออเดอร์!$P$3:$P$500,Orders_รวมออเดอร์!$C$3:$C$500,A{i},Orders_รวมออเดอร์!$Q$3:$Q$500,"<>ยกเลิก")').number_format = "#,##0.00"
        ws_dash.cell(row=i, column=8, value=f'=IFERROR(G{i}/C{i},0)').number_format = "0.0%"
        for col in range(1, 9):
            c = ws_dash.cell(row=i, column=col)
            c.border = CELL_BORDER
            if col > 1:
                c.font = f_body
            if i % 2 == 0:
                c.fill = fill_zebra

    # Totals Row 13
    ws_dash.cell(row=13, column=1, value="รวมทั้งหมด").font = f_bold
    for col in range(2, 8):
        col_let = get_column_letter(col)
        c = ws_dash.cell(row=13, column=col, value=f"=SUM({col_let}9:{col_let}12)")
        c.font = f_bold
        c.number_format = "#,##0" if col == 2 else "#,##0.00"
    m_tot = ws_dash.cell(row=13, column=8, value="=IFERROR(G13/C13,0)")
    m_tot.font = f_bold
    m_tot.number_format = "0.0%"
    for col in range(1, 9):
        c = ws_dash.cell(row=13, column=col)
        c.fill = fill_soft
        c.border = CELL_BORDER

    # Pending payment quick box
    ws_dash.merge_cells("A15:C15")
    ws_dash["A15"] = "จำนวนบิลรอโอน (ต้องติดตาม):"
    ws_dash["A15"].font = f_bold
    ws_dash["A15"].fill = fill_warn
    ws_dash["D15"] = '=COUNTIF(Orders_รวมออเดอร์!Q3:Q500,"รอโอน")'
    ws_dash["D15"].font = f_bold
    ws_dash["D15"].fill = fill_warn
    ws_dash["D15"].number_format = '#,##0" บิล"'
    ws_dash.merge_cells("E15:G15")
    ws_dash["E15"] = "ยอดรอโอนรวม (ดูข้อความทวงคอลัมน์ R):"
    ws_dash["E15"].font = f_bold
    ws_dash["E15"].fill = fill_warn
    ws_dash["H15"] = '=SUMIF(Orders_รวมออเดอร์!Q3:Q500,"รอโอน",Orders_รวมออเดอร์!K3:K500)'
    ws_dash["H15"].font = f_bold
    ws_dash["H15"].fill = fill_warn
    ws_dash["H15"].number_format = "#,##0.00"
    for col in range(1, 9):
        ws_dash.cell(row=15, column=col).border = CELL_BORDER

    # ------------------------------------------------------------------
    # Sheet 4: Audit_เช็กซ้ำตกหล่น (Duplicate & Negative-Margin Formula Audit)
    # ------------------------------------------------------------------
    ws_aud.merge_cells("A1:E1")
    ws_aud["A1"] = "Audit ตรวจสอบบิลซ้ำ & ออเดอร์ขาดทุนอัตโนมัติ (สูตรล้วน)"
    ws_aud["A1"].font = f_title
    ws_aud["A1"].fill = fill_primary
    ws_aud["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_aud.row_dimensions[1].height = 30

    for idx, h in enumerate(["Order_ID", "Channel", "Net_Profit", "ตรวจเลขบิลซ้ำ", "ตรวจขาดทุน"], start=1):
        c = ws_aud.cell(row=2, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_deep
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = CELL_BORDER

    for r in range(3, 27):
        ws_aud.cell(row=r, column=1, value=f'=IF(Orders_รวมออเดอร์!A{r}="","",Orders_รวมออเดอร์!A{r})')
        ws_aud.cell(row=r, column=2, value=f'=IF(Orders_รวมออเดอร์!C{r}="","",Orders_รวมออเดอร์!C{r})')
        p_c = ws_aud.cell(row=r, column=3, value=f'=IF(Orders_รวมออเดอร์!A{r}="",0,Orders_รวมออเดอร์!P{r})')
        p_c.number_format = "#,##0.00"
        ws_aud.cell(row=r, column=4, value=f'=IF(A{r}="","",IF(COUNTIF(Orders_รวมออเดอร์!$A$3:$A$500,A{r})>1,"ซ้ำ! ตรวจบิล","ปกติ"))')
        ws_aud.cell(row=r, column=5, value=f'=IF(A{r}="","",IF(C{r}<0,"ขาดทุน! เช็กส่วนลด","กำไรปกติ"))')
        for col in range(1, 6):
            cell = ws_aud.cell(row=r, column=col)
            cell.font = f_body
            cell.border = CELL_BORDER
            if r % 2 == 0:
                cell.fill = fill_zebra

    # Column widths
    widths_dash = {1: 18, 2: 14, 3: 15, 4: 13, 5: 14, 6: 14, 7: 16, 8: 13}
    for col, w in widths_dash.items():
        ws_dash.column_dimensions[get_column_letter(col)].width = w
    widths_ord = {
        1: 15, 2: 12, 3: 14, 4: 12, 5: 14, 6: 10, 7: 26, 8: 8, 9: 11,
        10: 12, 11: 13, 12: 12, 13: 14, 14: 11, 15: 12, 16: 13, 17: 13, 18: 44
    }
    for col, w in widths_ord.items():
        ws_ord.column_dimensions[get_column_letter(col)].width = w
    widths_sku = {1: 10, 2: 28, 3: 15, 4: 15, 5: 14, 6: 4, 7: 14, 8: 13, 9: 34}
    for col, w in widths_sku.items():
        ws_sku.column_dimensions[get_column_letter(col)].width = w
    widths_aud = {1: 16, 2: 14, 3: 14, 4: 18, 5: 20}
    for col, w in widths_aud.items():
        ws_aud.column_dimensions[get_column_letter(col)].width = w

    ws_ord.freeze_panes = "A3"
    ws_aud.freeze_panes = "A3"
    ws_sku.freeze_panes = "A3"

    wb.save(out_path)


def build_pdpa_html(out_path: Path) -> None:
    content = r"""<!DOCTYPE html>
<html lang="th">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>PDPA Chat-to-Order Tool (Offline) — ORDER Pro Kit v1.0</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@500;700&family=IBM+Plex+Sans+Thai:wght@400;600;700&display=swap" rel="stylesheet">
  <style>
    :root { --primary:#1F4D3A; --accent:#D9693B; --bg:#F1F5EF; --ink:#16231D; --border:#CBD8D0; }
    * { box-sizing:border-box; }
    body { margin:0; font-family:'IBM Plex Sans Thai',sans-serif; background:var(--bg); color:var(--ink); padding:24px; line-height:1.55; }
    .wrap { max-width:980px; margin:0 auto; }
    .hdr { background:var(--primary); color:#fff; padding:20px 24px; border-radius:14px; margin-bottom:18px; }
    .hdr h1 { margin:0 0 6px; font-size:1.5rem; }
    .hdr p { margin:0; color:#D4E7DD; font-size:0.92rem; }
    .grid { display:grid; grid-template-columns:1fr 1fr; gap:16px; }
    .card { background:#fff; border:1px solid var(--border); border-radius:12px; padding:18px; margin-bottom:16px; }
    h2 { margin:0 0 8px; font-size:1.08rem; color:var(--primary); }
    textarea { width:100%; min-height:170px; padding:12px; border:1.5px solid var(--border); border-radius:8px; font-family:inherit; font-size:0.9rem; }
    .btns { display:flex; gap:8px; flex-wrap:wrap; margin-top:10px; }
    button { border:0; border-radius:8px; padding:10px 16px; font-family:inherit; font-weight:700; cursor:pointer; font-size:0.9rem; }
    .b-accent { background:var(--accent); color:#fff; }
    .b-pri { background:var(--primary); color:#fff; }
    .b-soft { background:#E3EDE7; color:var(--primary); }
    .stat { margin-top:8px; font-size:0.84rem; font-weight:600; color:var(--primary); }
    pre { background:#13261E; color:#EAF3EE; padding:12px; border-radius:8px; white-space:pre-wrap; font-size:0.84rem; max-height:220px; overflow:auto; }
    @media (max-width:780px){ .grid{ grid-template-columns:1fr; } body{ padding:12px; } }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="hdr">
      <h1>เครื่องมือซ่อนข้อมูลลูกค้า (PDPA Offline) &amp; แปลงแชตเป็น CSV เข้า Excel</h1>
      <p>ทำงานในเบราว์เซอร์เครื่องคุณ 100% — ไม่มีอินเทอร์เน็ตก็ใช้ได้ และไม่มีการอัปโหลดข้อมูลลูกค้าไปเซิร์ฟเวอร์ใดทั้งสิ้น</p>
    </div>

    <div class="grid">
      <div class="card">
        <h2>ขั้นที่ 1: วางแชตลูกค้าดิบประจำวัน</h2>
        <textarea id="raw" placeholder="ตัวอย่าง:
คุณสมชาย โทร 081-234-5678 ส่งบ้านเลขที่ 99/12 ต.สุเทพ อ.เมือง จ.เชียงใหม่ 50200 สั่งคุกกี้เนยสด 2 กล่อง โอนแล้วครับ บัตร 1-2345-67890-12-3"></textarea>
        <div class="btns">
          <button class="b-accent" id="btn-scrub">ซ่อนข้อมูล PDPA + สร้างคำสั่ง Gemini</button>
          <button class="b-soft" id="btn-sample">ใส่ตัวอย่างทดสอบ</button>
        </div>
        <div class="stat" id="scrub-stat">สถานะ: รอวางข้อความแชต</div>
      </div>

      <div class="card">
        <h2>ขั้นที่ 2: ข้อความที่ซ่อนข้อมูลแล้ว &amp; Prompt</h2>
        <pre id="prompt-out">กดปุ่มซ่อนข้อมูลฝั่งซ้าย ระบบจะตัดเบอร์โทร เลขบัตร 13 หลัก เลขบัญชี และที่อยู่ให้อัตโนมัติ</pre>
        <div class="btns">
          <button class="b-pri" id="btn-copy">คัดลอก Prompt ไปวางใน Gemini</button>
        </div>
      </div>
    </div>

    <div class="card">
      <h2>ขั้นที่ 3: วางตาราง TSV ที่ได้จาก Gemini แล้วโหลดเป็นไฟล์ CSV (รองรับภาษาไทยใน Excel)</h2>
      <textarea id="tsv-in" style="min-height:110px;" placeholder="วางตารางที่คั่นด้วย Tab (TSV) จาก Gemini ที่นี่ แล้วกดปุ่มดาวน์โหลดด้านล่าง"></textarea>
      <div class="btns">
        <button class="b-pri" id="btn-csv">ดาวน์โหลด orders_cleaned_utf8.csv</button>
      </div>
      <div class="stat" id="csv-stat"></div>
    </div>
  </div>
  <script>
    function scrubText(input) {
      let c = 0;
      let out = input;
      const rules = [
        [/\b\d{1}-?\d{4}-?\d{5}-?\d{2}-?\d{1}\b/g, "[เลขบัตรประชาชนถูกซ่อน-PDPA]"],
        [/0[689]\d[- ]?\d{3}[- ]?\d{4}/g, "[เบอร์โทรถูกซ่อน-PDPA]"],
        [/\b\d{3}-\d{1}-\d{5}-\d{1}\b/g, "[เลขบัญชีถูกซ่อน-PDPA]"],
        [/\b\d{10,12}\b/g, "[ตัวเลขยาวถูกซ่อน-PDPA]"],
        [/(บ้านเลขที่|เลขที่|หมู่ที่|ต\.|ตำบล|อ\.|อำเภอ|แขวง|เขต|จ\.|จังหวัด)[^\n,;]{2,45}/g, "[ที่อยู่ถูกซ่อน-PDPA]"],
        [/\b[1-9]\d{4}\b/g, "[รหัสไปรษณีย์ถูกซ่อน]"]
      ];
      rules.forEach(([re, rep]) => {
        out = out.replace(re, () => { c += 1; return rep; });
      });
      return { text: out, count: c };
    }

    document.getElementById("btn-sample").addEventListener("click", () => {
      document.getElementById("raw").value =
        "คุณนภา โทร 089-456-7890 บ้านเลขที่ 45/8 ต.ในเมือง อ.เมือง 40000 เอาคุกกี้เนยสด 2 กล่อง กล่องละ 180 โอนแล้วค่ะ\n" +
        "คุณต้น โทร 092-111-2233 เลขที่ 12/3 แขวงจตุจักร เขตจตุจักร 10900 สั่งบราวนี่ 3 กล่อง กล่องละ 150 ยังไม่โอนครับ บัญชี 123-4-56789-0";
    });

    document.getElementById("btn-scrub").addEventListener("click", () => {
      const raw = document.getElementById("raw").value || "";
      if (!raw.trim()) return;
      const res = scrubText(raw);
      const prompt =
        "ช่วยแปลงแชตออเดอร์ที่ซ่อนข้อมูลส่วนบุคคลแล้วด้านล่าง เป็นตารางคั่นด้วย Tab (TSV) เพื่อวางเข้า Excel\n" +
        "คอลัมน์: Customer_Code\tSKU_or_Item\tQty\tUnit_Price\tPayment_Status\tNote\n" +
        "กติกา: ห้ามเดาราคาหรือจำนวนที่ไม่มีในแชต ให้เขียน CHECK ในช่อง Note แทน และห้ามสร้างเบอร์โทร/ที่อยู่เพิ่ม\n\n" +
        res.text;
      document.getElementById("prompt-out").textContent = prompt;
      document.getElementById("scrub-stat").textContent = `ซ่อนข้อมูลเสี่ยง PDPA เรียบร้อยแล้ว ${res.count} จุด — โปรดกวาดตาเช็กชื่อจริงก่อนส่งเข้า Gemini`;
    });

    document.getElementById("btn-copy").addEventListener("click", async () => {
      const txt = document.getElementById("prompt-out").textContent;
      try { await navigator.clipboard.writeText(txt); } catch (_e) {}
      document.getElementById("scrub-stat").textContent = "คัดลอก Prompt เรียบร้อย! เปิด Gemini แล้วกด Ctrl+V";
    });

    document.getElementById("btn-csv").addEventListener("click", () => {
      const tsv = (document.getElementById("tsv-in").value || "").trim();
      if (!tsv) { document.getElementById("csv-stat").textContent = "กรุณาวางตาราง TSV ก่อนครับ"; return; }
      const rows = tsv.split(/\r?\n/).map(line =>
        line.split("\t").map(cell => '"' + cell.replace(/"/g, '""').trim() + '"').join(",")
      );
      const csv = "\uFEFF" + rows.join("\r\n");
      const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = "orders_cleaned_utf8.csv";
      a.click();
      document.getElementById("csv-stat").textContent = `ดาวน์โหลดสำเร็จ (${rows.length} แถว) — เปิดใน Excel ภาษาไทยไม่เพี้ยน`;
    });
  </script>
</body>
</html>
"""
    out_path.write_text(content, encoding="utf-8")


def build_staff_md(out_path: Path) -> None:
    content = """# 03 — คู่มือ 4 พนักงาน AI (Google Gemini Gems) + แม่แบบ `store_truth.md`

> ใช้บัญชี Google Gemini ที่มีอยู่ได้เลย ไม่ต้องเสียค่าเช่า AI ตัวอื่นเพิ่ม

---

## ส่วนที่ 1: แม่แบบไฟล์ความจริงร้าน (`store_truth_template.md`)

คัดลอกไปแก้ให้เป็นข้อมูลจริงของร้านคุณ แล้วบันทึกเป็นไฟล์ `.txt` หรือ `.md` เพื่ออัปโหลดเข้า Gemini Gems ทั้ง 4 ตัว:

```markdown
# STORE TRUTH FILE (แหล่งความจริงเดียวของร้าน)
- ชื่อร้าน: [กรอกชื่อร้าน]
- จุดขายหลัก: [เช่น ทำสดใหม่ทุกเช้า / รับประกันเปลี่ยนของหากเสียหายภายใน 3 วัน]
- เวลาเปิด-ปิด & รอบส่ง: [เช่น 09:00–18:00 น. ตัดรอบส่ง 16:00 น.]
- ช่องทางติดต่อ & ชำระเงิน: [LINE / โอนธนาคาร / COD]
- โทนภาษา: สุภาพ เป็นกันเอง ลงท้าย "ค่ะ/นะคะ" อีโมจิไม่เกิน 1 ตัวต่อข้อความ

## รายการสินค้าและราคา (รวมต้นทุนไว้ให้ Gem วางแผนโปรใช้)
| SKU | ชื่อสินค้า | ราคาขาย (บาท) | ต้นทุน/ชิ้น (บาท) | หมายเหตุ |
| :--- | :--- | :---: | :---: | :--- |
| CK-001 | คุกกี้เนยสดกระปุก 250g | 180 | 68 | เก็บได้ 14 วัน |

## ค่าจัดส่ง & กติกาห้ามเดา
- ค่าส่งเหมา: [40 บาท / ส่งฟรีเมื่อครบ 500 บาท]
- เพดานส่วนลดสูงสุด: [15%]
- กฎเหล็ก: ห้ามบอกราคา โปรโมชัน สรรพคุณ อย. หรือค่าส่งที่ไม่มีในไฟล์นี้ หากไม่รู้ให้ตอบว่าจะส่งต่อให้เจ้าหน้าที่ตรวจสอบค่ะ
```

---

## ส่วนที่ 2: คำสั่งตั้งค่า 4 Gemini Gems

### Gem 1 — แอดมินตอบแชตลูกค้า
```text
คุณคือแอดมินตอบแชตของร้าน ตามไฟล์ store_truth.md ที่แนบไว้
1. ตอบเฉพาะข้อมูลที่มีในไฟล์เท่านั้น ห้ามเดาราคา สต็อก ค่าส่ง หรือวันหมดอายุ
2. ยึดโทนสุภาพ เป็นกันเอง ความยาว 2–5 บรรทัดต่อข้อความ อ่านง่ายบนมือถือ
3. ปิดท้ายด้วยการถามต่อเพื่อช่วยปิดการขาย หรือขอให้ลูกค้าแจ้งจำนวน/รสที่สนใจ
4. หากคำถามอยู่นอกไฟล์ (เช่น สั่งทำจำนวนมาก/เคลมสินค้าเสียหาย/จัดส่งต่างประเทศ) ให้แจ้งว่า "ขออนุญาตส่งต่อให้เจ้าหน้าที่เช็กและตอบกลับโดยเร็วนะคะ"
5. ห้ามขอให้ลูกค้าพิมพ์เลขบัตรประชาชนหรือข้อมูลสำคัญเกินจำเป็น
```

### Gem 2 — คนเขียนแคปชันขายของ 3 สไตล์
```text
เมื่อฉันส่งคำอธิบายรูปสินค้าหรือจุดเด่นสั้นๆ ให้เขียนแคปชันขายของ 3 สไตล์โดยอ้างอิงเฉพาะข้อมูลใน store_truth.md:
- แบบที่ 1: สั้น กระชับ ขี้เล่น (2–3 บรรทัด)
- แบบที่ 2: เล่าเรื่อง/แก้ปัญหาลูกค้า (3–4 บรรทัด)
- แบบที่ 3: ขายตรงพร้อมราคาและรอบส่งจริง (2–3 บรรทัด)
ทุกแบบต้องมีแฮชแท็กตรงกลุ่ม 3 คำ และ CTA ให้ทักแชต ห้ามแต่งรีวิวปลอมหรือเคลมเกินจริง
```

### Gem 3 — คนตรวจข้อมูลแชตก่อนลง Excel
```text
หน้าที่ของคุณคือแปลงข้อความแชตประจำวันที่ซ่อนเบอร์โทร/ที่อยู่แล้ว ให้เป็นตารางสรุปออเดอร์ (Customer_Code | SKU | จำนวน | ราคาต่อหน่วย | สถานะโอน | จุดต้องเช็ก)
กติกาเหล็ก:
- ห้ามบวกยอดรวมหรือคำนวณกำไรสุทธิแทนสูตร Excel (ให้ส่งเฉพาะตารางข้อมูลดิบที่สะอาดแล้วแจ้งให้ฉันวางในไฟล์ 01_MultiChannel_Order_Consolidator_TH_EN.xlsx)
- หากรายการไหนไม่ระบุจำนวน รส หรือราคา ให้ใส่คำว่า CHECK ในช่องสุดท้าย ห้ามเดา
```

### Gem 4 — คนวางแผนโปรโมชันสัปดาห์หน้า (คุมกำไร)
```text
เมื่อฉันวางตัวเลขสรุปยอดขายจากไฟล์ Excel ให้เสนอแผนโปรโมชันเพียง 1 แผนสำหรับสัปดาห์หน้า:
1. สินค้าเป้าหมาย + เหตุผลจากตัวเลขจริงที่ฉันให้มา
2. เงื่อนไขโปรโมชัน (ห้ามลดเกินเพดานใน store_truth.md และคำนวณกำไรสุทธิต่อชิ้นหลังหักต้นทุนให้ตรวจซ้ำได้)
3. วันที่ควรโพสต์ + ข้อความพาดหัว 1 ประโยค
4. หากยังไม่รู้ค่า GP ช่องทางไหน ให้ระบุเตือนตรงๆ อย่าเดาตัวเลข
```
"""
    out_path.write_text(content, encoding="utf-8")


def render_html_to_pdf(edge_bin: str, html_path: Path, pdf_path: Path) -> None:
    uri = html_path.resolve().as_uri()
    subprocess.check_call(
        [
            edge_bin,
            "--headless=new",
            "--disable-gpu",
            "--no-pdf-header-footer",
            "--virtual-time-budget=2500",
            f"--print-to-pdf={pdf_path}",
            uri,
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


def render_html_to_png(edge_bin: str, html_path: Path, png_path: Path, w: int = 1280, h: int = 720) -> None:
    uri = html_path.resolve().as_uri()
    subprocess.check_call(
        [
            edge_bin,
            "--headless=new",
            "--disable-gpu",
            "--hide-scrollbars",
            f"--window-size={w},{h}",
            "--virtual-time-budget=2500",
            f"--screenshot={png_path}",
            uri,
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


def build_quickstart_pdf(edge_bin: str, out_pdf: Path) -> None:
    guide_html = f"""<!DOCTYPE html>
<html lang="th">
<head>
  <meta charset="UTF-8">
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@500;700&family=IBM+Plex+Sans+Thai:wght@400;600;700&display=swap" rel="stylesheet">
  <style>
    @page {{ size: A4; margin: 16mm; }}
    body {{ font-family:'IBM Plex Sans Thai',sans-serif; color:#16231D; margin:0; line-height:1.58; font-size:13.5px; }}
    .banner {{ background:#1F4D3A; color:#fff; padding:20px 24px; border-radius:10px; margin-bottom:18px; }}
    .banner h1 {{ margin:0 0 4px; font-size:22px; }}
    .banner p {{ margin:0; color:#D4E7DD; font-size:12.5px; }}
    h2 {{ color:#1F4D3A; font-size:16px; border-bottom:2px solid #E3EDE7; padding-bottom:4px; margin:18px 0 8px; }}
    table {{ width:100%; border-collapse:collapse; margin:10px 0 14px; font-size:12.5px; }}
    th {{ background:#153628; color:#fff; padding:7px 9px; text-align:left; }}
    td {{ border:1px solid #CBD8D0; padding:7px 9px; vertical-align:top; }}
    .step {{ background:#F1F5EF; border-left:4px solid #D9693B; padding:10px 14px; border-radius:4px; margin:9px 0; }}
    .warn {{ background:#FDF0E7; border:1px solid #E6B9A4; padding:10px 14px; border-radius:6px; margin-top:16px; color:#8C3414; font-size:12.5px; }}
    code {{ font-family:'IBM Plex Mono',monospace; background:#E3EDE7; padding:1px 5px; border-radius:3px; font-size:12px; }}
  </style>
</head>
<body>
  <div class="banner">
    <h1>ORDER Pro Kit v1.0 — คู่มือเริ่มต้นฉบับย่อ (5 นาทีพร้อมใช้)</h1>
    <p>PromptCraft TH · ระบบรวมออเดอร์ คำนวณกำไรจริง และทีมพนักงาน AI บน Google Gemini</p>
  </div>

  <h2>รายการไฟล์ในชุดแพ็กเกจ</h2>
  <table>
    <tr><th>ไฟล์</th><th>หน้าที่หลัก</th></tr>
    <tr><td><code>01_MultiChannel_Order_Consolidator_TH_EN.xlsx</code></td><td>ไฟล์ Excel 4 ชีตสูตรอัตโนมัติ 100% (Dashboard กำไรสุทธิ, รวมออเดอร์ 4 ช่องทาง, SKU/ต้นทุน/ค่า GP, Audit เช็กบิลซ้ำและขาดทุน)</td></tr>
    <tr><td><code>02_Chat_To_Order_PDPA_Tool.html</code></td><td>เว็บแอปออฟไลน์ซ่อนเบอร์โทร/เลขบัตร/ที่อยู่ลูกค้าก่อนส่งเข้า Gemini และแปลงตาราง TSV กลับเป็นไฟล์ CSV เปิด Excel ภาษาไทยไม่เพี้ยน</td></tr>
    <tr><td><code>03_Gemini_Prompts_4_AI_Staff.md</code></td><td>คำสั่งพร้อมใช้สำหรับสร้าง 4 พนักงาน AI ใน Google Gemini Gems + แม่แบบ <code>store_truth.md</code></td></tr>
    <tr><td><code>04_QuickStart_Guide_TH.pdf</code></td><td>คู่มือเริ่มต้นฉบับย่อที่กำลังอ่านอยู่นี้</td></tr>
  </table>

  <h2>ขั้นตอนใช้งานจริง 4 ขั้น</h2>
  <div class="step"><strong>ขั้นที่ 1 — ตั้งค่าราคาและต้นทุนจริง:</strong> เปิดไฟล์ <code>01_MultiChannel_Order_Consolidator_TH_EN.xlsx</code> ไปที่ชีต <code>SKU_ต้นทุน</code> แก้รายชื่อสินค้า ต้นทุน และค่า GP% ล่าสุดของ Shopee / TikTok Shop (แก้แค่หน้านี้หน้าเดียว)</div>
  <div class="step"><strong>ขั้นที่ 2 — ซ่อนข้อมูล PDPA จากแชต:</strong> ดับเบิลคลิกเปิดไฟล์ <code>02_Chat_To_Order_PDPA_Tool.html</code> วางแชตประจำวันแล้วกดปุ่มซ่อนข้อมูล ระบบจะลบเบอร์โทร เลขบัตร และที่อยู่ทันทีแบบออฟไลน์</div>
  <div class="step"><strong>ขั้นที่ 3 — ให้ Gemini แปลงเป็นตาราง &amp; โหลด CSV:</strong> คัดลอก Prompt ไปวางใน Gemini แล้วนำตาราง TSV ที่ได้มาวางกลับลงขั้นที่ 3 เพื่อดาวน์โหลดไฟล์ <code>orders_cleaned_utf8.csv</code></div>
  <div class="step"><strong>ขั้นที่ 4 — วางเข้า Excel &amp; ตรวจกำไรจริง:</strong> นำข้อมูลวางในชีต <code>Orders_รวมออเดอร์</code> ชีต <code>Dashboard_สรุปกำไร</code> และข้อความทวงยอดสุภาพ (คอลัมน์ R) จะคำนวณให้อัตโนมัติทันที พร้อมเช็กบิลซ้ำในชีต <code>Audit_เช็กซ้ำตกหล่น</code></div>

  <h2>แนวปฏิบัติเพื่อความปลอดภัย (PDPA &amp; ตัวเลขจริง)</h2>
  <div class="warn">
    <strong>ข้อควรจำสำคัญ:</strong>
    1) ตัวเลขทั้งหมดในไฟล์ตัวอย่างเป็นข้อมูลจำลองเพื่อสาธิตสูตรเท่านั้น กรุณาลบและใส่ข้อมูลจริงของร้านก่อนใช้งาน ·
    2) ห้ามใช้ AI คำนวณยอดเงินสุทธิหรือกำไรแทนสูตร Excel ·
    3) ค่าธรรมเนียม Shopee / TikTok Shop อาจเปลี่ยนตามหมวดสินค้าและโปรโมชัน โปรดตรวจสอบจาก Seller Centre ทุกเดือน
  </div>
</body>
</html>
"""
    with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False, encoding="utf-8") as tmp:
        tmp.write(guide_html)
        tmp_path = Path(tmp.name)
    try:
        render_html_to_pdf(edge_bin, tmp_path, out_pdf)
    finally:
        tmp_path.unlink(missing_ok=True)


def build_gumroad_covers(edge_bin: str) -> list[Path]:
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)
    cover1_html = """<!DOCTYPE html>
<html lang="th"><head><meta charset="UTF-8">
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@500;700&family=IBM+Plex+Sans+Thai:wght@400;600;700&display=swap" rel="stylesheet">
<style>
  *{box-sizing:border-box;} body{margin:0;width:1280px;height:720px;overflow:hidden;font-family:'IBM Plex Sans Thai',sans-serif;
  background:#153628;background-image:radial-gradient(rgba(255,255,255,0.08) 1.5px,transparent 1.5px);background-size:28px 28px;color:#fff;padding:54px 64px;display:flex;align-items:center;}
  .grid{display:grid;grid-template-columns:1.25fr 0.85fr;gap:42px;width:100%;align-items:center;}
  .badge{display:inline-block;padding:8px 16px;border-radius:999px;background:#D9693B;font-family:'IBM Plex Mono',monospace;font-size:18px;font-weight:700;margin-bottom:20px;}
  h1{margin:0 0 18px;font-size:58px;line-height:1.14;font-weight:700;letter-spacing:-0.02em;}
  p{margin:0 0 26px;font-size:24px;color:#D0E5DA;line-height:1.45;}
  .pills{display:flex;gap:12px;flex-wrap:wrap;}
  .pill{padding:10px 18px;border-radius:10px;background:rgba(255,255,255,0.1);border:1px solid rgba(255,255,255,0.22);font-size:18px;font-weight:600;}
  .card{background:#F1F5EF;color:#16231D;border-radius:20px;padding:30px;box-shadow:0 30px 70px rgba(0,0,0,0.4);}
  .card-title{font-family:'IBM Plex Mono',monospace;font-size:16px;font-weight:700;color:#1F4D3A;margin-bottom:14px;}
  .row{display:flex;justify-content:space-between;align-items:center;padding:12px 14px;background:#fff;border:1px solid #CBD8D0;border-radius:10px;margin-bottom:10px;font-size:17px;}
  .row strong{color:#1F4D3A;}
  .price-bar{margin-top:18px;background:#1F4D3A;color:#fff;padding:16px 20px;border-radius:12px;display:flex;justify-content:space-between;align-items:baseline;}
  .price-bar b{font-family:'IBM Plex Mono',monospace;font-size:36px;}
  .price-bar span{color:#FFD6C2;font-size:18px;font-weight:600;}
</style></head><body>
<div class="grid">
  <div>
    <span class="badge">ORDER PRO KIT v1.0 · TH / EN</span>
    <h1>รวมออเดอร์ &amp; กำไรสุทธิจริง ใน 5 นาที</h1>
    <p>Excel สูตรอัตโนมัติ 100% + ตัวซ่อนข้อมูล PDPA ออฟไลน์ + 4 พนักงาน AI (Gemini Gems) พร้อมคู่มือ PDF</p>
    <div class="pills">
      <span class="pill">Shopee · TikTok · LINE · FB</span>
      <span class="pill">ไม่เสียรายเดือนเพิ่ม</span>
      <span class="pill">เลขแม่นด้วยสูตรจริง</span>
    </div>
  </div>
  <div class="card">
    <div class="card-title">4 FILES INSIDE THE ZIP</div>
    <div class="row"><span>01. Excel Consolidator (4 ชีต)</span><strong>สูตรจริง</strong></div>
    <div class="row"><span>02. PDPA Chat Scrubber</span><strong>Offline HTML</strong></div>
    <div class="row"><span>03. 4 AI Staff Prompts</span><strong>Gemini Gems</strong></div>
    <div class="row"><span>04. QuickStart Guide</span><strong>PDF ภาษาไทย</strong></div>
    <div class="price-bar"><b>$12</b><span>ซื้อครั้งเดียว (~฿390)</span></div>
  </div>
</div></body></html>"""

    cover2_html = """<!DOCTYPE html>
<html lang="th"><head><meta charset="UTF-8">
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@500;700&family=IBM+Plex+Sans+Thai:wght@400;600;700&display=swap" rel="stylesheet">
<style>
  *{box-sizing:border-box;} body{margin:0;width:1280px;height:720px;overflow:hidden;font-family:'IBM Plex Sans Thai',sans-serif;
  background:#F1F5EF;background-image:radial-gradient(rgba(31,77,58,0.09) 1.5px,transparent 1.5px);background-size:24px 24px;color:#16231D;padding:52px 60px;}
  .top{display:flex;justify-content:space-between;align-items:center;gap:24px;margin-bottom:28px;}
  .top h2{margin:0;font-size:36px;color:#153628;line-height:1.22;}
  .tag{background:#1F4D3A;color:#fff;padding:10px 20px;border-radius:999px;font-family:'IBM Plex Mono',monospace;font-size:16px;font-weight:700;white-space:nowrap;flex-shrink:0;}
  .boxes{display:grid;grid-template-columns:1fr 1fr;gap:24px;}
  .box{background:#fff;border:2px solid #CBD8D0;border-top:6px solid #1F4D3A;border-radius:16px;padding:24px 26px;}
  .box.acc{border-top-color:#D9693B;}
  .box h3{margin:0 0 12px;font-size:24px;color:#1F4D3A;}
  .box.acc h3{color:#A9441D;}
  .box ul{margin:0;padding-left:22px;font-size:19px;line-height:1.65;color:#2E4239;}
  .foot{margin-top:26px;background:#13261E;color:#EAF3EE;padding:18px 24px;border-radius:12px;font-size:20px;display:flex;justify-content:space-between;align-items:center;}
  .foot b{color:#FFD6C2;}
</style></head><body>
<div class="top">
  <h2>ทำไมร้านค้าออนไลน์ต้องแยก "AI สรุปข้อความ" กับ "Excel สูตรจริง"</h2>
  <span class="tag">ZERO HALLUCINATION</span>
</div>
<div class="boxes">
  <div class="box acc">
    <h3>ปัญหาเมื่อให้แชต AI บวกเลขเอง</h3>
    <ul>
      <li>นับจำนวนออเดอร์ผิด / ตกหล่นบิลซ้ำ</li>
      <li>ลืมหักค่า GP Shopee / TikTok Shop</li>
      <li>เสี่ยงส่งเบอร์โทรและที่อยู่ลูกค้าหลุด (PDPA)</li>
      <li>ได้ข้อความทวงยอดแข็งกระด้างเสียลูกค้า</li>
    </ul>
  </div>
  <div class="box">
    <h3>สิ่งที่ชุด ORDER Pro Kit ทำให้คุณ</h3>
    <ul>
      <li>สูตร SUMIFS / COUNTIFS / VLOOKUP แม่น 100%</li>
      <li>ชีต Audit แจ้งเตือนบิลซ้ำ &amp; ออเดอร์ขาดทุนทันที</li>
      <li>ตัวซ่อนข้อมูล PDPA ออฟไลน์ในเบราว์เซอร์เครื่องเดียว</li>
      <li>ข้อความทวงยอดสุภาพพร้อมคัดลอกส่งในคอลัมน์ R</li>
    </ul>
  </div>
</div>
<div class="foot">
  <span>ใช้ได้กับ Microsoft Excel &amp; Google Sheets · ไม่ต้องเขียนโค้ด</span>
  <b>PromptCraft TH · $12 Lifetime</b>
</div></body></html>"""

    outputs = []
    for name, html_str in [("gumroad_cover_1280x720.png", cover1_html), ("gumroad_preview_2_1280x720.png", cover2_html)]:
        out_png = ASSETS_DIR / name
        with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False, encoding="utf-8") as tmp:
            tmp.write(html_str)
            tmp_path = Path(tmp.name)
        try:
            render_html_to_png(edge_bin, tmp_path, out_png, 1280, 720)
        finally:
            tmp_path.unlink(missing_ok=True)
        outputs.append(out_png)
    return outputs


def build_listing_and_scripts() -> list[Path]:
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)

    gumroad_md = ASSETS_DIR / "GUMROAD_LISTING_COPY.md"
    gumroad_md.write_text(
        """# Gumroad Listing Copy — ORDER Pro Kit v1.0 (`$12`)

- **Product Name:** `ORDER Pro Kit v1.0 — Multi-Channel Excel Consolidator + PDPA Gemini Tool (TH/EN)`
- **Price:** `$12` (Pay-what-you-want off / One-time purchase)
- **URL Slug Suggestion:** `order-pro-kit-th`
- **Upload File:** `dist/gumroad_order_pack_v1.0.zip`
- **Cover Images:** `gumroad_cover_1280x720.png` + `gumroad_preview_2_1280x720.png`
- **Tags:** `excel template`, `shopee`, `tiktok shop`, `gemini`, `ecommerce`, `thailand`, `solopreneur`, `pdpa`

## Summary (Paste into Gumroad Description)

หยุดเสียเวลารวมออเดอร์ด้วยมือและหยุดปัญหา AI บวกเลข/นับแก้วผิด!
ชุด **ORDER Pro Kit v1.0** ออกแบบมาสำหรับเจ้าของร้านค้าออนไลน์ (Shopee / TikTok Shop / LINE OA / Facebook) และ Solopreneur ที่ต้องการระบบ **คำนวณกำไรสุทธิจริง 100%** คู่กับ **Google Gemini** โดยไม่ต้องจ่ายค่ารายเดือนเพิ่ม

### สิ่งที่ได้รับทันทีหลังชำระเงิน (ไฟล์ ZIP 4 ไฟล์หลัก)
1. **`01_MultiChannel_Order_Consolidator_TH_EN.xlsx`** — ไฟล์ Excel 4 ชีตสูตรอัตโนมัติ 100% (`SUMIFS`, `COUNTIFS`, `VLOOKUP`, `COUNTIF`, `IFERROR`) แยกยอดขาย ค่า GP ค่าส่ง ต้นทุน กำไรสุทธิจริง ชีต Audit จับบิลซ้ำ/ขาดทุน และคอลัมน์ข้อความทวงยอดสุภาพอัตโนมัติ
2. **`02_Chat_To_Order_PDPA_Tool.html`** — เว็บแอปออฟไลน์ไฟล์เดียว ซ่อนเบอร์โทร เลขบัตร 13 หลัก เลขบัญชี และที่อยู่ลูกค้าก่อนส่งเข้า Gemini + แปลงตาราง TSV กลับเป็น CSV เปิดใน Excel ภาษาไทยไม่เพี้ยน
3. **`03_Gemini_Prompts_4_AI_Staff.md`** — คำสั่งตั้งค่า 4 พนักงาน AI ใน Google Gemini Gems พร้อมแม่แบบไฟล์ความจริงร้าน `store_truth_template.md`
4. **`04_QuickStart_Guide_TH.pdf`** — คู่มือเริ่มต้นฉบับย่อ อ่านจบใช้งานจริงได้ใน 5 นาที

> **English Note:** Includes a formula-driven 4-sheet Excel order & profit consolidator (Shopee, TikTok Shop, LINE OA, Facebook), an offline single-file HTML PDPA scrubber/TSV-to-CSV converter, 4 Gemini Gems staff system prompts, and a Thai QuickStart PDF. No monthly subscription required.

---

## เปิดปุ่มรับเงินบนเว็บ `/k/<keyword>` ใน 1 นาที
1. หลังกด Publish บน Gumroad คัดลอก URL สินค้าที่ได้ (เช่น `https://yourname.gumroad.com/l/order-pro-kit-th`)
2. นำไปวางในช่อง `gumroadUrl` ของไฟล์ `static/assets/products_config.js`
3. รัน `git add static/assets/products_config.js && git commit -m "Link live Gumroad URL" && git push`
""",
        encoding="utf-8",
    )

    tiktok_md = ASSETS_DIR / "TIKTOK_LAUNCH_PACK_3_POSTS.md"
    tiktok_md.write_text(
        """# ชุดคอนเทนต์เปิดตัว 3 โพสต์ (ใช้ 7 กฎไวรัล & ล็อกข้อ 1 `🔒`)

> **กฎ Anti-Shadowban:** ห้ามวางลิงก์เว็บในแคปชันหลักของ TikTok / IG Reels / Facebook — ให้วางลิงก์หน้า `/k/<keyword>` ใน **คอมเมนต์แรกที่ปักหมุด** หรือส่งทาง DM เท่านั้น และติ๊กเปิดเผยสื่อ AI หากใช้เสียง/ภาพสังเคราะห์

---

## โพสต์ที่ 1 — คลิปผังระบบ (`0:00–0:42`, คีย์เวิร์ด `ORDER`)
- **พาดหัวเฟรมแรก (ตรงเสียงพูด):** `ขาย 4 ช่องทาง แต่ยังรวมออเดอร์ด้วยมือ? ดู 4 ขั้นนี้` *(ล็อกขั้นที่ 4: `🔒 กันส่งข้อมูลลูกค้าหลุด`)*
- **วินาที 0–3 (Hook):** โชว์หน้าจอตาราง `Dashboard_สรุปกำไร` เต็มจอ + ป้าย `AI ทำ: สรุปแชต | Excel ทำ: บวกเลข 100%`
- **วินาที 4–13 (บอกของแจก):** `"พิมพ์คำว่า ORDER ไว้ใต้คลิป ผมส่งเครื่องมือประกอบคำสั่ง Gemini ฟรีให้ลองใช้"`
- **วินาที 14–36 (โครงสร้าง ชื่อ → ทำอะไรได้ → หลักฐานจริง):**
  1. `PDPA Offline` → ซ่อนเบอร์/ที่อยู่ลูกค้าก่อนวางใน Gemini → ทำในเบราว์เซอร์เครื่องเดียว ไม่มีอัปโหลดขึ้นเว็บ
  2. `Gemini จัดตาราง` → แปลงแชตวุ่นๆ เป็นตาราง TSV → ไม่เดาราคาที่ไม่ได้พิมพ์ไว้
  3. `Excel สูตรจริง` → แยกค่า GP Shopee/TikTok คำนวณกำไรสุทธิทันที → ผูกสูตร `SUMIFS` + `VLOOKUP` ครบทั้ง 4 ชีต
  4. `🔒 ปลดล็อกข้อ 4:` ชีต Audit จับบิลซ้ำและออเดอร์ขาดทุนให้อัตโนมัติก่อนตัดรอบ
- **ข้อจำกัด 1 ประโยค:** `"ค่า GP เปลี่ยนตามหมวดสินค้า เช็กหน้า Seller Centre ก่อนใช้นะครับ"`
- **แคปชัน (ห้ามวาง Prompt เต็ม!):**
  > `ขาย Shopee + TikTok + LINE แต่ยังรวมยอดด้วยมือทุกคืน? พิมพ์ ORDER ไว้ใต้คลิปนี้ เดี๋ยวส่งเว็บกรอกคำสั่ง Gemini ฟรีให้ลองใช้ครับ 👇 #ขายของออนไลน์ #แม่ค้าออนไลน์ #gemini #excel #solopreneur`
- **คอมเมนต์แรกปักหมุด:** `รับเครื่องมือฟรีรหัส ORDER ได้ที่: https://chaibancha.github.io/gemini-solopreneur-hub/k/order/`

---

## โพสต์ที่ 2 — Photo Carousel 6 สไลด์ (`คีย์เวิร์ด PROFIT`)
- **สไลด์ 1 (ปก):** `ขายดีแต่เงินหาย? 5 จุดที่แม่ค้าลืมหักก่อนตั้งราคา` (โลโก้ Shopee + TikTok + Excel)
- **สไลด์ 2:** `ค่า GP แพลตฟอร์ม` — อย่าตั้งราคาบวกต้นทุนเฉยๆ ลองสูตรใน `/k/profit`
- **สไลด์ 3:** `ค่ากล่อง + ค่าแพ็ก + ค่าส่งที่ร้านออกเอง` — ตัวกินกำไรเงียบชิ้นละ 15–40 บาท
- **สไลด์ 4:** `ส่วนลดคูปองทับซ้อน` — ตั้งเพดานลดไม่เกิน `15%` ด้วยตาราง 3 ระดับ
- **สไลด์ 5:** `อย่าให้แชต AI บวกเลขแทนสูตรจริง` — ใช้สูตร `Excel` ยืนยันกำไรสุทธิทุกครั้ง *(ป้าย `"ทดสอบจริงแล้ว"`)*
- **สไลด์ 6 (ปิด):** `เซฟไว้ก่อนตั้งราคาสินค้าใหม่ พิมพ์ PROFIT รับเครื่องมือคำนวณฟรีครับ`
- **คอมเมนต์แรกปักหมุด:** `เปิดเครื่องมือคำนวณราคา 3 ระดับ (PROFIT) ฟรี: https://chaibancha.github.io/gemini-solopreneur-hub/k/profit/`

---

## โพสต์ที่ 3 — คลิปสั้น `0:00–0:40` (`คีย์เวิร์ด STAFF`)
- **พาดหัวเฟรมแรก:** `ตั้งพนักงาน AI 4 ตำแหน่ง ใน Gemini ฟรี จากไฟล์ร้านใบเดียว` *(ล็อกตำแหน่ง 4: `🔒 กันตั้งโปรขาดทุน`)*
- **เนื้อหา:** (1) แอดมินแชต · (2) คนเขียนแคปชัน 3 สไตล์ · (3) คนคัดตารางแชตส่งเข้า Excel · (4) `🔒` คนวางแผนโปรที่ล็อกเพดานส่วนลดไม่ให้ขายขาดทุน
- **แคปชัน:**
  > `ใช้ Gemini อยู่แล้ว แต่อยากให้ช่วยงานทั้งร้านเหมือนมีทีม 4 คน? พิมพ์ STAFF ไว้ใต้คลิปนี้ครับ 👇 #gemini #aiช่วยขาย #ร้านค้าออนไลน์ #productivity #solopreneur`
- **คอมเมนต์แรกปักหมุด:** `ตั้งค่า 4 พนักงาน AI ด้วยตัวเองฟรี (STAFF): https://chaibancha.github.io/gemini-solopreneur-hub/k/staff/`
""",
        encoding="utf-8",
    )
    return [gumroad_md, tiktok_md]


def build_pack() -> Path:
    DIST_DIR.mkdir(parents=True, exist_ok=True)
    PACK_STAGE.mkdir(parents=True, exist_ok=True)
    edge_bin = find_edge()

    f_xlsx = PACK_STAGE / "01_MultiChannel_Order_Consolidator_TH_EN.xlsx"
    f_html = PACK_STAGE / "02_Chat_To_Order_PDPA_Tool.html"
    f_md = PACK_STAGE / "03_Gemini_Prompts_4_AI_Staff.md"
    f_pdf = PACK_STAGE / "04_QuickStart_Guide_TH.pdf"

    build_excel(f_xlsx)
    build_pdpa_html(f_html)
    build_staff_md(f_md)
    build_quickstart_pdf(edge_bin, f_pdf)

    with zipfile.ZipFile(ZIP_PATH, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for f in (f_xlsx, f_html, f_md, f_pdf):
            zf.write(f, arcname=f.name)

    build_gumroad_covers(edge_bin)
    build_listing_and_scripts()
    return ZIP_PATH


if __name__ == "__main__":
    zp = build_pack()
    print(f"Built ORDER Pro Kit ZIP: {zp} ({zp.stat().st_size:,} bytes)")
