"""
รายงานรับ - จ่ายพัสดุประจำเดือน (คลังพัสดุ 1)
ทดแทน SKIO-รับจ่ายเรียงตามประเภทและชื่อวัสดุ_A4.rpt

ดึงจาก SKMOVE (สมุดเคลื่อนไหวสต๊อก) ของคลัง STORE = '1' ตามวันที่ตัดสต๊อก (UPDATESTOCKDATETIME)
ในช่วงวันที่เลือก จัดกลุ่มตามประเภทพัสดุ (STOCK_MASTER.CATEGORY -> StockCategory)
แล้วเรียงตามชื่อพัสดุ 1 แถวต่อ 1 รหัสพัสดุ

กติกาการนับ (ตรวจกับรายงานตัวอย่างเดือน พ.ย. 2569 แล้ว):
- รับ  = แถว NATUREISOUT = 0 (ใบรับ DOCUMENTTYPE 1)
- จ่าย = แถว NATUREISOUT = 1 (ใบเบิก DOCUMENTTYPE 32)
         + ใบรับที่ ADDSTOCK = 9 (รับแล้วจ่ายทันที ไม่เข้าสต๊อก เช่น ครุภัณฑ์/งานจ้าง)
         ซึ่งระบบไม่สร้างแถวจ่ายแยก จึงนับยอดรับนั้นเป็นยอดจ่ายด้วย
- จำนวนเงิน = UPDATEFIFOCOST (ต้นทุนรวมของแถว), ราคา = จำนวนเงิน / จำนวน
"""
import io
from datetime import date, datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from db_connection import run_query
from depreciation_builder import (
    THAI_FONT,
    _BORDER,
    _GROUP_FILL,
    _HEADER_FILL,
    to_thai_date,
)

STORE_CODE = "1"
STORE_LABEL = "พัสดุ1"
HOSPITAL_NAME = "โรงพยาบาลสระบุรี"

# ลำดับหมวดหลักในรายงาน (StockMainCategory.MainCategoryName) - ครุภัณฑ์ขึ้นก่อนตามรายงานเดิม
MAIN_CATEGORY_ORDER = ["ครุภัณฑ์", "วัสดุ", "งานจ้าง"]

# ตัวกรองบนหน้าเว็บ -> รายชื่อหมวดหลักที่ดึง (None = ทุกหมวด)
MAIN_CATEGORY_FILTERS = {
    "asset_material": ("ครุภัณฑ์และวัสดุ", ["ครุภัณฑ์", "วัสดุ"]),
    "asset": ("ครุภัณฑ์", ["ครุภัณฑ์"]),
    "material": ("วัสดุ", ["วัสดุ"]),
    "service": ("งานจ้าง", ["งานจ้าง"]),
    "all": ("ทั้งหมด", None),
}


def fetch_receive_issue_data(start_date: date, end_date: date, main_categories: list = None) -> pd.DataFrame:
    """start_date รวม, end_date รวม (ทั้งวัน)"""
    sql = """
    SELECT
        mv.STOCKCODE,
        dbo.GetSSBName(sm.THAINAME) AS ItemName,
        sm.CATEGORY,
        sc.CategoryName,
        smc.MainCategoryName,
        uc.UnitName,
        mv.ADDSTOCK,
        mv.NATUREISOUT,
        mv.UPDATEQTY,
        mv.UPDATEFIFOCOST,
        dbo.GetSSBName(bg.THAINAME) AS BudgetName,
        -- เรียงชื่อด้วย collation ภาษาไทยของ SQL Server ให้ลำดับตรงกับรายงานเดิม (Python เรียงสระไทยไม่เหมือน)
        DENSE_RANK() OVER (ORDER BY dbo.GetSSBName(sm.THAINAME) COLLATE Thai_CI_AS) AS NameRank
    FROM SKMOVE mv
    LEFT JOIN STOCK_MASTER sm ON sm.STOCKCODE = mv.STOCKCODE
    LEFT JOIN StockCategory sc ON sc.MainCategory = sm.MAINCATEGORY AND sc.Category = sm.CATEGORY
    LEFT JOIN StockMainCategory smc ON smc.MainCategory = sm.MAINCATEGORY
    LEFT JOIN UnitCode uc ON uc.UnitCode = mv.UNITCODE
    LEFT JOIN SYSCONFIG bg ON bg.CODE = mv.PURCHASEBUDGETCODE AND bg.CTRLCODE = 120010
    WHERE mv.STORE = ?
      AND mv.UPDATESTOCKDATETIME >= ? AND mv.UPDATESTOCKDATETIME < DATEADD(day, 1, ?)
    """
    params = [STORE_CODE, start_date, end_date]
    if main_categories:
        sql += f" AND smc.MainCategoryName IN ({', '.join('?' * len(main_categories))})"
        params.extend(main_categories)
    df = run_query(sql, params=params)
    if df.empty:
        return df

    qty = df["UPDATEQTY"].fillna(0).astype(float)
    amt = df["UPDATEFIFOCOST"].fillna(0).astype(float)
    is_in = df["NATUREISOUT"] == 0
    is_out = (df["NATUREISOUT"] != 0) | (is_in & (df["ADDSTOCK"] == 9))
    df["RecvQty"] = qty.where(is_in, 0.0)
    df["RecvAmt"] = amt.where(is_in, 0.0)
    df["IssueQty"] = qty.where(is_out, 0.0)
    df["IssueAmt"] = amt.where(is_out, 0.0)
    df["CategoryLabel"] = df["CategoryName"].fillna("(ไม่ระบุประเภท)")
    df["CATEGORY"] = df["CATEGORY"].fillna("")
    order = {name: i for i, name in enumerate(MAIN_CATEGORY_ORDER)}
    df["MainOrder"] = df["MainCategoryName"].map(order).fillna(len(order)).astype(int)
    df["ItemName"] = df["ItemName"].fillna("")
    return df


def summarize_items(df: pd.DataFrame) -> pd.DataFrame:
    """รวมเป็น 1 แถวต่อรหัสพัสดุ เรียงตามประเภทแล้วตามชื่อ"""
    def budgets(s):
        names = [b for b in dict.fromkeys(s.dropna()) if b]
        return ", ".join(names)

    items = (
        df.groupby(["MainOrder", "CATEGORY", "CategoryLabel", "STOCKCODE"], sort=False)
        .agg(
            ItemName=("ItemName", "first"),
            NameRank=("NameRank", "min"),
            UnitName=("UnitName", "first"),
            RecvQty=("RecvQty", "sum"),
            RecvAmt=("RecvAmt", "sum"),
            IssueQty=("IssueQty", "sum"),
            IssueAmt=("IssueAmt", "sum"),
            Budgets=("BudgetName", budgets),
        )
        .reset_index()
    )
    items["RecvPrice"] = (items["RecvAmt"] / items["RecvQty"]).where(items["RecvQty"] != 0, 0.0)
    items["IssuePrice"] = (items["IssueAmt"] / items["IssueQty"]).where(items["IssueQty"] != 0, 0.0)
    return items.sort_values(["MainOrder", "CATEGORY", "NameRank", "STOCKCODE"]).reset_index(drop=True)


_COLUMNS_WIDTHS = [6, 16, 44, 9, 9, 13, 15, 9, 13, 15, 30]
# คอลัมน์ตัวเลข: (คอลัมน์ Excel, ฟิลด์, รูปแบบ)
_NUM_FIELDS = [
    (5, "RecvQty", "#,##0.##"), (6, "RecvPrice", "#,##0.00"), (7, "RecvAmt", "#,##0.00"),
    (8, "IssueQty", "#,##0.##"), (9, "IssuePrice", "#,##0.00"), (10, "IssueAmt", "#,##0.00"),
]


def _font(size=14, bold=False):
    return Font(name=THAI_FONT, size=size, bold=bold)


def _write_total_row(ws, row, label_b, label_c, totals, size=14):
    ws.cell(row, 2, label_b)
    ws.cell(row, 3, label_c)
    for col in range(1, 12):
        c = ws.cell(row, col)
        c.font = _font(size, True)
        c.fill = _GROUP_FILL
        c.border = _BORDER
    ws.cell(row, 2).alignment = Alignment(horizontal="center")
    for col, field, fmt in _NUM_FIELDS:
        c = ws.cell(row, col, round(totals[field], 2))
        c.number_format = fmt
        c.alignment = Alignment(horizontal="center" if field.endswith("Qty") else "right")


def build_excel_bytes(items: pd.DataFrame, start_date: date, end_date: date, scope_label: str = "") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "รับ-จ่ายพัสดุ"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "6:7"
    for i, w in enumerate(_COLUMNS_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.merge_cells("A1:K1")
    c = ws.cell(1, 1, f"รายงานรับ - จ่ายพัสดุ ( {STORE_LABEL} )")
    c.font = _font(18, True)
    c.alignment = Alignment(horizontal="center")
    ws.cell(3, 1, HOSPITAL_NAME).font = _font(14, True)
    ws.cell(4, 1, "ชื่อรายงาน : รับจ่ายเรียงตามประเภทและชื่อพัสดุ").font = _font(14)
    if scope_label:
        ws.cell(3, 5, f"หมวด : {scope_label}").font = _font(14)
    ws.merge_cells("E4:F4")
    ws.cell(4, 5, to_thai_date(start_date)).font = _font(14)
    ws.cell(4, 7, "ถึง").font = _font(14)
    ws.merge_cells("H4:I4")
    ws.cell(4, 8, to_thai_date(end_date)).font = _font(14)
    pc = ws.cell(4, 11, f"พิมพ์ {datetime.now():%d/%m/%Y %H:%M}")
    pc.font = _font(12)
    pc.alignment = Alignment(horizontal="right")

    # หัวตาราง 2 แถว
    for rng in ("A6:A7", "B6:B7", "C6:C7", "D6:D7", "E6:G6", "H6:J6", "K6:K7"):
        ws.merge_cells(rng)
    heads = {1: "ที่", 2: "รหัสพัสดุ", 3: "รายการ", 4: "หน่วย", 5: "รายการรับ", 8: "รายการจ่าย", 11: "แหล่งเงิน"}
    for col, text in heads.items():
        ws.cell(6, col, text)
    for col, text in zip(range(5, 11), ["จำนวน", "ราคา", "จำนวนเงิน"] * 2):
        ws.cell(7, col, text)
    for r in (6, 7):
        for col in range(1, 12):
            c = ws.cell(r, col)
            c.font = _font(14, True)
            c.fill = _HEADER_FILL
            c.border = _BORDER
            c.alignment = Alignment(horizontal="center", vertical="center")

    row = 8
    if items.empty:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=11)
        ws.cell(row, 1, "ไม่พบข้อมูลตามเงื่อนไขที่เลือก").font = _font(14)
        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    sum_fields = [f for _, f, _ in _NUM_FIELDS]
    grand = {f: 0.0 for f in sum_fields}
    seq = 0
    for cat_label, cdf in items.groupby("CategoryLabel", sort=False):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=11)
        gc = ws.cell(row, 1, cat_label)
        gc.font = _font(14, True)
        gc.fill = _GROUP_FILL
        gc.border = _BORDER
        row += 1

        for _, r in cdf.iterrows():
            seq += 1
            values = {1: seq, 2: r["STOCKCODE"], 3: r["ItemName"], 4: r["UnitName"], 11: r["Budgets"]}
            for col in range(1, 12):
                c = ws.cell(row, col, values.get(col))
                c.font = _font(14)
                c.border = _BORDER
                c.alignment = Alignment(vertical="top", wrap_text=col in (3, 11),
                                        horizontal="center" if col in (1, 2, 4) else None)
            for col, field, fmt in _NUM_FIELDS:
                val = float(r[field])
                c = ws.cell(row, col, round(val, 2) if val else 0)
                c.number_format = fmt
                c.alignment = Alignment(vertical="top",
                                        horizontal="center" if field.endswith("Qty") else "right")
            row += 1

        # ช่อง "ราคา" ในแถวรวมเป็นผลบวกราคาต่อหน่วย ตามรูปแบบรายงานเดิม
        sub = {f: float(cdf[f].sum()) for f in sum_fields}
        _write_total_row(ws, row, "รวม", cat_label, sub)
        row += 1
        for f in sum_fields:
            grand[f] += sub[f]

    row += 1
    _write_total_row(ws, row, "รวมทั้งสิ้น", f"{len(items)} รายการ", grand, size=15)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
