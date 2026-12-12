"""
ตรรกะรายงานค่าเสื่อมราคา (Depreciation) - ใช้ร่วมกันทั้ง 2 รายงาน:
- รายละเอียด ตามแหล่งเงิน (AS_MAS_รายงานค่าเสื่อมราคารายละเอียด_ตามแหล่ง.rpt)
- สรุป ตามกลุ่มงาน (AS_MAS_รายงานค่าเสื่อมราคา_สรุปตามกลุ่มงาน_ปร.rpt)

สูตรคำนวณ ตรวจสอบกับตัวอย่างไฟล์ .xls จริงแล้ว ตรงกันทุกตัวเลข:
- ปีงบประมาณไทย (ต.ค.-ก.ย.) โดย ASMSTYEAR.YEAR = ปี พ.ศ. ของงบ - 543 (เช่น งบ 2569 -> YEAR=2026)
- คอลัมน์ DEPREAMT1..DEPREAMT12 คือค่าเสื่อมรายเดือนแบบ "เดือนงบประมาณ" ไม่ใช่เดือนปฏิทิน
  (ต.ค.=1, พ.ย.=2, ธ.ค.=3, ม.ค.=4, ก.พ.=5, มี.ค.=6, เม.ย.=7, พ.ค.=8, มิ.ย.=9, ก.ค.=10, ส.ค.=11, ก.ย.=12)
- ค่าเสื่อมประจำเดือน = DEPREAMT{n}
- ค่าเสื่อมประจำปี (สะสมในปีงบนั้นจนถึงเดือนที่เลือก) = SUM(DEPREAMT1..DEPREAMT{n})
- ค่าเสื่อมสะสม (ตั้งแต่ได้มา) = BFWVALUEDEPRE (ยกมาต้นปีงบ) + ค่าเสื่อมประจำปี
- มูลค่ารวม = QTY * PRICE, มูลค่าสุทธิ = มูลค่ารวม - ค่าเสื่อมสะสม

ยืนยันด้วยตัวอย่างจริง: ASSETCODE 1100-001-0001/016, งบประมาณ 2569 (=YEAR 2026), ณ สิ้นเดือนสิงหาคม (fiscal month 11)
-> เดือน 71,321.47 / ปี 770,732.02 / สะสม ~8,080,032 / กลุ่ม "เงินงบประมาณ" > "อาคารถาวร"  ตรงกับไฟล์ตัวอย่างทุกค่า
"""
import calendar
import io
from datetime import date

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side, NamedStyle
from openpyxl.utils import get_column_letter

from db_connection import run_query

THAI_MONTHS = [
    "", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
    "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม",
]

THAI_FONT = "TH Sarabun New"
_THIN = Side(style="thin", color="000000")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEADER_FILL = PatternFill("solid", fgColor="D9D9D9")
_GROUP_FILL = PatternFill("solid", fgColor="F2F2F2")
_SUBGROUP_FILL = PatternFill("solid", fgColor="FAFAFA")


def to_thai_date(value) -> str:
    if value is None or pd.isna(value):
        return ""
    ts = pd.Timestamp(value)
    return f"{ts.day} {THAI_MONTHS[ts.month]} {ts.year + 543}"


def fiscal_year_and_column(calendar_year: int, calendar_month: int):
    """แปลง (ปี ค.ศ., เดือนปฏิทิน) -> (ASMSTYEAR.YEAR, ลำดับเดือนงบประมาณ 1-12)"""
    if calendar_month >= 10:
        asmst_year = calendar_year + 1
        fiscal_col = calendar_month - 9
    else:
        asmst_year = calendar_year
        fiscal_col = calendar_month + 3
    return asmst_year, fiscal_col


def fiscal_be_label(asmst_year: int) -> str:
    return str(asmst_year + 543)


def resolve_reportable_month(calendar_year: int, calendar_month: int, max_back: int = 12):
    """เดือนที่เลือกอาจยังไม่มีค่าเสื่อมที่ปิดงวดเลย (เช่น เพิ่งขึ้นปีงบใหม่ ต.ค. ระบบต้นทาง
    ยังไม่รันค่าเสื่อมให้ใคร) ถ้าเจอแบบนี้ให้ถอยไปเดือนก่อนหน้าทีละเดือนจนกว่าจะเจอเดือนที่
    มีข้อมูลจริงอย่างน้อย 1 รายการ (สูงสุด max_back เดือน) แล้วคืนเดือนนั้นแทน"""
    year, month = calendar_year, calendar_month
    for _ in range(max_back):
        asmst_year, fiscal_col = fiscal_year_and_column(year, month)
        col = f"DEPREAMT{fiscal_col}"
        result = run_query(
            f"SELECT TOP 1 1 AS has_data FROM ASMSTYEAR WHERE YEAR = ? AND {col} IS NOT NULL",
            params=(asmst_year,),
        )
        if not result.empty:
            return year, month
        month -= 1
        if month == 0:
            month = 12
            year -= 1
    return year, month


def fetch_depreciation_data(
    calendar_year: int,
    calendar_month: int,
    division=None,
    dept=None,
    section=None,
) -> pd.DataFrame:
    asmst_year, fiscal_col = fiscal_year_and_column(calendar_year, calendar_month)
    depre_cols = ", ".join(f"y.DEPREAMT{i}" for i in range(1, 13))

    # ตัดครุภัณฑ์ที่ตัดจำหน่ายไปแล้ว ณ วันที่รายงาน (สิ้นเดือนที่เลือก) ออก
    # ถ้าตัดจำหน่ายหลังจากเดือนที่เลือก ยังถือว่าถืออยู่ ณ วันนั้น จึงยังต้องแสดง
    last_day = calendar.monthrange(calendar_year, calendar_month)[1]
    as_of_date = date(calendar_year, calendar_month, last_day)

    conditions = [
        # a genuine disposal needs BOTH DISPOSCODE and DISPOSDATETIME; if either is
        # missing (e.g. a transfer cleared DISPOSCODE but left a stale DISPOSDATETIME
        # behind, or vice versa) treat the asset as not disposed. If both are set, the
        # asset is disposed/transferred-out, full stop - don't look at ASMSTTF transfer
        # history at all. We used to treat a later ASMSTTF row as "undoing" the disposal,
        # but that log isn't reliable evidence of physical reuse here: confirmed on real
        # disposed/transferred-out assets (7440-011-0002/468, /1331, 7440-013-0001/767)
        # that still had later ASMSTTF rows - sometimes same location, sometimes a real
        # division/dept change - none of which meant the asset actually came back into use
        "(cm.DISPOSCODE IS NULL OR cm.DISPOSDATETIME IS NULL OR cm.DISPOSDATETIME > ?)",
        # don't show assets acquired after the report's as-of month
        "cm.ACQDATETIME <= ?",
    ]
    params = [as_of_date, as_of_date]

    if division:
        conditions.append("cm.LOCATEDIVISION = ?")
        params.append(division)
    if dept:
        conditions.append("cm.LOCATEDEPT = ?")
        params.append(dept)
    if section:
        conditions.append("cm.LOCATESECTION = ?")
        params.append(section)

    where_clause = " AND ".join(conditions) if conditions else "1=1"
    # SUM(DISTINCT ...) ไม่ใช่ SUM ธรรมดา: ถ้าครุภัณฑ์ถูกโอนย้ายข้ามหน่วยงาน (GLDEPT) กลางปี
    # ASMSTYEAR จะมีหลายแถวต่อปีเดียวกัน บางครั้งเป็นการ "ปันส่วน" จริง (ค่าแต่ละแถวต่างกัน คงบวกตามปกติ)
    # แต่บางครั้งเป็นข้อมูลซ้ำเป๊ะ (ทุกแถวค่าเท่ากันทุกตัว) ซึ่งถ้าบวกตรงๆ จะได้ยอดเบิ้ล ทำให้มูลค่าสุทธิติดลบ
    # (พบจริง 2,261 รายการทั้งฐานข้อมูล) SUM(DISTINCT) ทำให้ค่าที่ซ้ำเป๊ะถูกนับครั้งเดียว โดยไม่กระทบ
    # กรณีปันส่วนจริงที่ค่าต่างกัน
    #
    # BFWVALUEDEPRE ("ยกมาต้นปี") ต่างจาก DEPREAMT: เมื่อโอนย้ายกลางปีจริง แถวหลังการโอนจะเก็บ
    # BFWVALUEDEPRE เป็นยอดสะสม ณ จุดโอน (รวมของแถวก่อนหน้าไปแล้ว) ไม่ใช่คนละก้อนที่ต้องบวกเพิ่ม -
    # ถ้าใช้ SUM(DISTINCT) จะบวกยอดสะสมซ้ำ (พบจริงเช่น 7440-001-0001/1191 ที่โอนย้าย GLDEPT กลางปี
    # 2569 ทำให้ยอดสะสมเบิ้ล) ใช้ MIN() แทน เพื่อเอาเฉพาะยอดยกมาต้นปีจริงของแถวแรกสุด (กรณีซ้ำเป๊ะ
    # MIN ก็ให้ผลเหมือน SUM(DISTINCT) เพราะมีค่าเดียว)
    depre_sum_cols = ", ".join(f"SUM(DISTINCT DEPREAMT{i}) AS DEPREAMT{i}" for i in range(1, 13))

    sql = f"""
    WITH YearAgg AS (
        SELECT ASSETCODE, SUFFIX, MIN(BFWVALUEDEPRE) AS BFWVALUEDEPRE, {depre_sum_cols}
        FROM ASMSTYEAR
        WHERE YEAR = ?
        GROUP BY ASSETCODE, SUFFIX
    )
    SELECT
        cm.ASSETCODE,
        cm.SUFFIX,
        dbo.GetSSBName(ISNULL(cm.THAINAME, m.THAINAME)) AS AssetName,
        COALESCE(cm.ACQDATETIME, m.FIRSTDATETIME) AS AcqDate,
        cm.QTY,
        cm.PRICE,
        cm.LOCATEDIVISION,
        div.DivisionName,
        cm.ARTICLEGROUP,
        dbo.GetSSBName(ag.THAINAME) AS ArticleGroupName,
        cm.PURCHASEBUDGETCODE,
        dbo.GetSSBName(bg.THAINAME) AS BudgetName,
        y.BFWVALUEDEPRE,
        {depre_cols},
        dep.TOTALVALUEDEPRE AS AllTimeAccumDepre,
        dep.DEPREPERCENT,
        dep.SCRAPVALUE
    FROM ASMSTCM cm
    JOIN ASMST m ON m.ASSETCODE = cm.ASSETCODE
    -- DEPREGROUP='1' = ขึ้นบัญชีสินทรัพย์ (depreciated); '2' items are below the
    -- capitalization threshold and belong to the low-value report, not this one
    JOIN ASMSTDEP dep ON dep.ASSETCODE = cm.ASSETCODE AND dep.SUFFIX = cm.SUFFIX AND dep.DEPREGROUP = '1'
    LEFT JOIN YearAgg y ON y.ASSETCODE = cm.ASSETCODE AND y.SUFFIX = cm.SUFFIX
    LEFT JOIN Division div ON cm.LOCATEDIVISION = div.Division
    LEFT JOIN SYSCONFIG ag ON ag.CODE = cm.ARTICLEGROUP AND ag.CTRLCODE = 100012
    LEFT JOIN SYSCONFIG bg ON bg.CODE = cm.PURCHASEBUDGETCODE AND bg.CTRLCODE = 120010
    WHERE {where_clause}
    ORDER BY cm.PURCHASEBUDGETCODE, cm.ARTICLEGROUP, cm.ASSETCODE
    """
    params = [asmst_year] + params

    df = run_query(sql, params=tuple(params))
    if df.empty:
        return df

    depre_amt_cols = [f"DEPREAMT{i}" for i in range(1, fiscal_col + 1)]
    # assets with no ASMSTYEAR row for the selected fiscal year have already
    # finished depreciating in an earlier year (no more movement to report this
    # year), but they must still appear - carry their all-time accumulated
    # depreciation from ASMSTDEP instead of dropping them from the report
    has_year_row = df["BFWVALUEDEPRE"].notna()
    df["DepreMonth"] = df[f"DEPREAMT{fiscal_col}"].fillna(0.0)
    df["DepreYearCum"] = df[depre_amt_cols].fillna(0.0).sum(axis=1)
    df["AccumDepre"] = df["BFWVALUEDEPRE"].fillna(0.0) + df["DepreYearCum"]
    df.loc[~has_year_row, "AccumDepre"] = df.loc[~has_year_row, "AllTimeAccumDepre"].fillna(0.0)
    df["TotalValue"] = df["QTY"].fillna(0.0) * df["PRICE"].fillna(0.0)
    # ไม่ครอบเพดานมูลค่าสุทธิไว้ที่มูลค่าซากอีกต่อไป - เคยลองทำแล้วพบว่ามันกลบตัวเลขที่ผิดจริง
    # (ค่าเสื่อมรายเดือนในฐานข้อมูลต้นทางผิด เช่น ตั้งไว้ตามราคาเดิมก่อนแก้ไขราคาทรัพย์สิน) ให้ดูเหมือน
    # ถูกต้อง (1 บาทเป๊ะ) ทั้งที่ค่าจริงควรเป็นเลขอื่น ปล่อยให้ติดลบให้เห็นชัดแทน จะได้ไปแก้ที่ต้นทาง
    #
    # แต่ถ้าใกล้เคียงมูลค่าซากมากๆ (ภายใน 5 สตางค์ เช่น 0.99 แทนที่จะเป็น 1.00) เป็นแค่เศษปัดเลข
    # จากราคาทรัพย์สินที่มีทศนิยม ไม่ใช่ค่าเสื่อมผิดจริง - ปัดให้เท่ากับมูลค่าซากพอดี
    scrap_value = df["SCRAPVALUE"].fillna(1.0)
    near_scrap = (df["TotalValue"] - df["AccumDepre"] - scrap_value).abs() <= 0.05
    df.loc[near_scrap, "AccumDepre"] = df.loc[near_scrap, "TotalValue"] - scrap_value[near_scrap]
    df["NetValue"] = df["TotalValue"] - df["AccumDepre"]
    # ตัวเลข "อายุการใช้งาน" (ปี) ตามระเบียบพัสดุ - คงที่ต่อหมวดครุภัณฑ์ (DEPREPERCENT เป็นอัตรา
    # เส้นตรงต่อปี เช่น 4% = 25 ปี, 12.5% = 8 ปี) เท่ากับสูตรในรายงานต้นฉบับ 100/DEPREPERCENT
    df["UsefulLifeYears"] = (100.0 / df["DEPREPERCENT"].replace(0, pd.NA)).round()
    df["AcqDateThai"] = df["AcqDate"].apply(to_thai_date)
    df["BudgetLabel"] = df["BudgetName"].fillna("(ไม่ระบุแหล่งเงิน)")
    df["ArticleGroupLabel"] = (
        "(" + df["ARTICLEGROUP"].fillna("") + ") " + df["ArticleGroupName"].fillna("")
    )
    df["DivisionLabel"] = df["DivisionName"].fillna("(ไม่ระบุฝ่าย)")
    return df


_DETAIL_COLUMNS = ["รหัส", "รายการ", "วันเดือนปี", "จำนวน", "มูลค่ารวม",
                    "ค่าเสื่อม ประจำเดือน", "ค่าเสื่อม ประจำปี", "สะสม", "มูลค่าสุทธิ"]
_DETAIL_WIDTHS = [16, 38, 14, 8, 14, 14, 14, 14, 14]


def _sheet_header(ws, n_cols, title, fiscal_be, month_label, print_dt):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    c = ws.cell(1, 1, title)
    c.font = Font(name=THAI_FONT, size=18, bold=True)
    c.alignment = Alignment(horizontal="center")

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
    c2 = ws.cell(2, 1, f"รายงานทรัพย์สิน ณ สิ้นเดือน{month_label} {fiscal_be}")
    c2.font = Font(name=THAI_FONT, size=13)
    c2.alignment = Alignment(horizontal="center")
    return 4


def _write_detail_totals(ws, row, sum_fields, totals, font_size):
    for col_idx, f in sum_fields:
        c = ws.cell(row, col_idx, round(totals[f], 2))
        c.font = Font(name=THAI_FONT, size=font_size, bold=True)
        if col_idx == 4:
            c.number_format = "#,##0"
            c.alignment = Alignment(horizontal="center")
        else:
            c.number_format = "#,##0.00"
            c.alignment = Alignment(horizontal="right")


# สไตล์แถวข้อมูลแบบ NamedStyle ลงทะเบียนครั้งเดียวต่อไฟล์ - เดิมสร้าง Font/Alignment ใหม่ทุกช่อง
# (~120,000 ช่อง) ทำให้บน server ใช้เวลาเกือบ 30 วินาที ใกล้ timeout 60 วินาทีของ nginx
_STYLE_DETAIL = "depre_detail"
_STYLE_DETAIL_CENTER = "depre_detail_center"
_STYLE_DETAIL_MONEY = "depre_detail_money"


def _register_detail_styles(wb):
    for name, align, num_fmt in [
        (_STYLE_DETAIL, None, None),
        (_STYLE_DETAIL_CENTER, "center", None),
        (_STYLE_DETAIL_MONEY, "right", "#,##0.00"),
    ]:
        st = NamedStyle(name=name)
        st.font = Font(name=THAI_FONT, size=12)
        st.border = _BORDER
        if align:
            st.alignment = Alignment(horizontal=align)
        if num_fmt:
            st.number_format = num_fmt
        wb.add_named_style(st)


def build_detail_excel_bytes(df: pd.DataFrame, calendar_year: int, calendar_month: int) -> bytes:
    asmst_year, _ = fiscal_year_and_column(calendar_year, calendar_month)
    fiscal_be = fiscal_be_label(asmst_year)
    month_label = THAI_MONTHS[calendar_month]

    wb = Workbook()
    _register_detail_styles(wb)
    ws = wb.active
    ws.title = "รายละเอียดค่าเสื่อม"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    n_cols = len(_DETAIL_COLUMNS)
    for i, w in enumerate(_DETAIL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    row = _sheet_header(ws, n_cols, "รายงานค่าเสื่อมราคา รายละเอียด ตามแหล่งเงิน", fiscal_be, month_label, None)

    if df.empty:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
        ws.cell(row, 1, "ไม่พบข้อมูลตามเงื่อนไขที่เลือก")
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.getvalue()

    # คอลัมน์ที่มีผลรวม (ลำดับคอลัมน์ใน Excel -> ชื่อฟิลด์ใน df)
    sum_fields = [(4, "QTY"), (5, "TotalValue"), (6, "DepreMonth"), (7, "DepreYearCum"),
                  (8, "AccumDepre"), (9, "NetValue")]
    grand_totals = {f: 0.0 for _, f in sum_fields}
    grand_count = 0

    for budget_label, bdf in df.groupby("BudgetLabel", sort=False):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
        gc = ws.cell(row, 1, budget_label)
        gc.font = Font(name=THAI_FONT, size=14, bold=True)
        gc.fill = _GROUP_FILL
        row += 1

        for art_label, adf in bdf.groupby("ArticleGroupLabel", sort=False):
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
            ac = ws.cell(row, 1, art_label)
            ac.font = Font(name=THAI_FONT, size=13, bold=True)
            ac.fill = _SUBGROUP_FILL
            row += 1

            for col_idx, label in enumerate(_DETAIL_COLUMNS, start=1):
                cell = ws.cell(row, col_idx, label)
                cell.font = Font(name=THAI_FONT, size=12, bold=True)
                cell.fill = _HEADER_FILL
                cell.alignment = Alignment(horizontal="center")
                cell.border = _BORDER
            row += 1

            sub_totals = {f: 0.0 for _, f in sum_fields}
            for _, r in adf.iterrows():
                values = [
                    r["ASSETCODE"],
                    r["AssetName"],
                    r["AcqDateThai"],
                    r["QTY"],
                    r["TotalValue"],
                    r["DepreMonth"],
                    r["DepreYearCum"],
                    r["AccumDepre"],
                    r["NetValue"],
                ]
                for col_idx, value in enumerate(values, start=1):
                    cell = ws.cell(row, col_idx, value)
                    cell.style = (_STYLE_DETAIL_MONEY if col_idx >= 5
                                  else _STYLE_DETAIL_CENTER if col_idx == 4 else _STYLE_DETAIL)
                for _, f in sum_fields:
                    if pd.notna(r[f]):
                        sub_totals[f] += float(r[f])
                row += 1

            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
            tc = ws.cell(row, 1, f"รวม {art_label} ({len(adf)} รายการ)")
            tc.font = Font(name=THAI_FONT, size=12, bold=True)
            tc.alignment = Alignment(horizontal="right")
            _write_detail_totals(ws, row, sum_fields, sub_totals, 12)
            row += 2

            for _, f in sum_fields:
                grand_totals[f] += sub_totals[f]
            grand_count += len(adf)

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    gcell = ws.cell(row, 1, f"รวมทั้งสิ้น ({grand_count} รายการ)")
    gcell.font = Font(name=THAI_FONT, size=14, bold=True)
    gcell.alignment = Alignment(horizontal="right")
    _write_detail_totals(ws, row, sum_fields, grand_totals, 14)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


_SOURCE_SUMMARY_COLUMNS = [
    "แหล่งเงิน / ประเภท", "จำนวน (เดือนก่อนหน้า)", "มูลค่ารวม (เดือนก่อนหน้า)",
    "จำนวน", "มูลค่ารวม", "อายุการใช้งาน (ปี)", "ค่าเสื่อม ประจำเดือน",
    "ค่าเสื่อมราคา ประจำปี", "ค่าเสื่อมราคา สะสม", "มูลค่าสุทธิ",
]
_SOURCE_SUMMARY_WIDTHS = [34, 14, 16, 10, 16, 14, 14, 16, 16, 16]


def build_source_summary_excel_bytes(
    df: pd.DataFrame, calendar_year: int, calendar_month: int, prev_df: pd.DataFrame = None
) -> bytes:
    asmst_year, _ = fiscal_year_and_column(calendar_year, calendar_month)
    fiscal_be = fiscal_be_label(asmst_year)
    month_label = THAI_MONTHS[calendar_month]

    wb = Workbook()
    ws = wb.active
    ws.title = "สรุปตามแหล่งเงิน"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    n_cols = len(_SOURCE_SUMMARY_COLUMNS)
    for i, w in enumerate(_SOURCE_SUMMARY_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    row = _sheet_header(ws, n_cols, "รายงานค่าเสื่อมราคา สรุปตามแหล่งเงิน", fiscal_be, month_label, None)

    if df.empty:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
        ws.cell(row, 1, "ไม่พบข้อมูลตามเงื่อนไขที่เลือก")
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.getvalue()

    for col_idx, label in enumerate(_SOURCE_SUMMARY_COLUMNS, start=1):
        cell = ws.cell(row, col_idx, label)
        cell.font = Font(name=THAI_FONT, size=13, bold=True)
        cell.fill = _HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = _BORDER
    row += 1

    prev_agg = None
    if prev_df is not None and not prev_df.empty:
        prev_agg = prev_df.groupby(["BudgetLabel", "ArticleGroupLabel"], sort=False).agg(
            prev_count=("ASSETCODE", "count"),
            prev_value=("TotalValue", "sum"),
        )

    def _prev_lookup(budget_label, art_label):
        if prev_agg is None or (budget_label, art_label) not in prev_agg.index:
            return 0, 0.0
        r = prev_agg.loc[(budget_label, art_label)]
        return int(r["prev_count"]), float(r["prev_value"])

    grand_prev_count = 0
    grand_prev_value = 0.0
    grand_count = 0
    grand_value = 0.0
    grand_month = 0.0
    grand_year = 0.0
    grand_accum = 0.0
    grand_net = 0.0

    # centered (not right-aligned numeric) columns: group label, prev count, count
    _CENTER_COLS = {2, 4}

    for budget_label, bdf in df.groupby("BudgetLabel", sort=False):
        agg = bdf.groupby("ArticleGroupLabel", sort=False).agg(
            count=("ASSETCODE", "count"),
            TotalValue=("TotalValue", "sum"),
            UsefulLifeYears=("UsefulLifeYears", "first"),
            DepreMonth=("DepreMonth", "sum"),
            DepreYearCum=("DepreYearCum", "sum"),
            AccumDepre=("AccumDepre", "sum"),
            NetValue=("NetValue", "sum"),
        ).reset_index()

        sub_prev_count = 0
        sub_prev_value = 0.0
        for _, r in agg.iterrows():
            prev_count, prev_value = _prev_lookup(budget_label, r["ArticleGroupLabel"])
            sub_prev_count += prev_count
            sub_prev_value += prev_value
            values = [
                r["ArticleGroupLabel"], prev_count, prev_value, r["count"], r["TotalValue"],
                r["UsefulLifeYears"], r["DepreMonth"], r["DepreYearCum"], r["AccumDepre"], r["NetValue"],
            ]
            for col_idx, value in enumerate(values, start=1):
                cell = ws.cell(row, col_idx, value)
                cell.font = Font(name=THAI_FONT, size=12)
                cell.border = _BORDER
                if col_idx in _CENTER_COLS:
                    cell.alignment = Alignment(horizontal="center")
                elif col_idx >= 2:
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right")
            row += 1

        sub_count = int(agg["count"].sum())
        sub_value = float(agg["TotalValue"].sum())
        sub_month = float(agg["DepreMonth"].sum())
        sub_year = float(agg["DepreYearCum"].sum())
        sub_accum = float(agg["AccumDepre"].sum())
        sub_net = float(agg["NetValue"].sum())

        tc = ws.cell(row, 1, f"รวม {budget_label}")
        tc.font = Font(name=THAI_FONT, size=12, bold=True)
        tc.fill = _GROUP_FILL
        for col_idx, val in [
            (2, sub_prev_count), (3, sub_prev_value), (4, sub_count), (5, sub_value),
            (7, sub_month), (8, sub_year), (9, sub_accum), (10, sub_net),
        ]:
            c = ws.cell(row, col_idx, val)
            c.font = Font(name=THAI_FONT, size=12, bold=True)
            c.fill = _GROUP_FILL
            if col_idx in _CENTER_COLS:
                c.alignment = Alignment(horizontal="center")
            else:
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right")
        ws.cell(row, 6).fill = _GROUP_FILL
        row += 1

        grand_prev_count += sub_prev_count
        grand_prev_value += sub_prev_value
        grand_count += sub_count
        grand_value += sub_value
        grand_month += sub_month
        grand_year += sub_year
        grand_accum += sub_accum
        grand_net += sub_net

    gcell = ws.cell(row, 1, "รวมทั้งสิ้น")
    gcell.font = Font(name=THAI_FONT, size=14, bold=True)
    for col_idx, val in [
        (2, grand_prev_count), (3, grand_prev_value), (4, grand_count), (5, grand_value),
        (7, grand_month), (8, grand_year), (9, grand_accum), (10, grand_net),
    ]:
        c = ws.cell(row, col_idx, val)
        c.font = Font(name=THAI_FONT, size=14, bold=True)
        if col_idx in _CENTER_COLS:
            c.alignment = Alignment(horizontal="center")
        else:
            c.number_format = "#,##0.00"
            c.alignment = Alignment(horizontal="right")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


_SUMMARY_COLUMNS = ["ฝ่าย/หน่วยงาน", "หมวดครุภัณฑ์", "จำนวนรายการ", "มูลค่ารวม",
                     "ค่าเสื่อม ประจำเดือน", "ค่าเสื่อม ประจำปี", "สะสม", "มูลค่าสุทธิ"]
_SUMMARY_WIDTHS = [30, 30, 12, 16, 16, 16, 16, 16]


def build_summary_excel_bytes(df: pd.DataFrame, calendar_year: int, calendar_month: int) -> bytes:
    asmst_year, _ = fiscal_year_and_column(calendar_year, calendar_month)
    fiscal_be = fiscal_be_label(asmst_year)
    month_label = THAI_MONTHS[calendar_month]

    wb = Workbook()
    ws = wb.active
    ws.title = "สรุปค่าเสื่อมตามกลุ่มงาน"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    n_cols = len(_SUMMARY_COLUMNS)
    for i, w in enumerate(_SUMMARY_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    row = _sheet_header(ws, n_cols, "รายงานค่าเสื่อมราคา สรุปตามกลุ่มงาน", fiscal_be, month_label, None)

    if df.empty:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
        ws.cell(row, 1, "ไม่พบข้อมูลตามเงื่อนไขที่เลือก")
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.getvalue()

    for col_idx, label in enumerate(_SUMMARY_COLUMNS, start=1):
        cell = ws.cell(row, col_idx, label)
        cell.font = Font(name=THAI_FONT, size=13, bold=True)
        cell.fill = _HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = _BORDER
    row += 1

    grand = dict(count=0, value=0.0, month=0.0, year=0.0, accum=0.0, net=0.0)

    grouped = df.groupby(["DivisionLabel", "ArticleGroupLabel"], sort=False)
    agg = grouped.agg(
        count=("ASSETCODE", "count"),
        TotalValue=("TotalValue", "sum"),
        DepreMonth=("DepreMonth", "sum"),
        DepreYearCum=("DepreYearCum", "sum"),
        AccumDepre=("AccumDepre", "sum"),
        NetValue=("NetValue", "sum"),
    ).reset_index()

    for _, r in agg.iterrows():
        values = [
            r["DivisionLabel"], r["ArticleGroupLabel"], r["count"],
            r["TotalValue"], r["DepreMonth"], r["DepreYearCum"], r["AccumDepre"], r["NetValue"],
        ]
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row, col_idx, value)
            cell.font = Font(name=THAI_FONT, size=13)
            cell.border = _BORDER
            if col_idx >= 4:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")
            elif col_idx == 3:
                cell.alignment = Alignment(horizontal="center")
        row += 1
        grand["count"] += r["count"]
        grand["value"] += r["TotalValue"]
        grand["month"] += r["DepreMonth"]
        grand["year"] += r["DepreYearCum"]
        grand["accum"] += r["AccumDepre"]
        grand["net"] += r["NetValue"]

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    gcell = ws.cell(row, 1, "รวมทั้งสิ้น")
    gcell.font = Font(name=THAI_FONT, size=14, bold=True)
    gcell.alignment = Alignment(horizontal="right")
    for col_idx, val in [(3, grand["count"]), (4, grand["value"]), (5, grand["month"]),
                          (6, grand["year"]), (7, grand["accum"]), (8, grand["net"])]:
        c = ws.cell(row, col_idx, val)
        c.font = Font(name=THAI_FONT, size=14, bold=True)
        if col_idx != 3:
            c.number_format = "#,##0.00"
        c.alignment = Alignment(horizontal="right")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
