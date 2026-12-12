"""
เว็บแอปสำหรับหน่วยงาน - กรอกฟอร์มเลือกฝ่าย/แผนก/งาน และวันที่
เพื่อสร้างรายงานตรวจครุภัณฑ์ประจำปี (ที่กรองของตัดจำหน่ายแล้วออกให้อัตโนมัติ)

วิธีรัน:
    python app.py
แล้วเปิดเบราว์เซอร์ไปที่ http://localhost:5000

หมายเหตุ: ค่าเริ่มต้นรันแบบ localhost เท่านั้น (เข้าได้เฉพาะเครื่องนี้)
ถ้าต้องการให้เครื่องอื่นในหน่วยงานเข้าถึงผ่านเครือข่ายภายในได้ ต้องเปลี่ยน host
เป็น "0.0.0.0" ด้านล่าง - ควรปรึกษาฝ่าย IT ก่อน เพราะจะเปิดพอร์ตนี้ให้เครื่องอื่น
ในเครือข่ายเรียกเข้ามาได้ และควรพิจารณาเพิ่มการยืนยันตัวตนก่อนใช้งานจริง
"""
import os
from datetime import date, timedelta
from io import BytesIO

import pyodbc
from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.middleware.proxy_fix import ProxyFix

import depreciation_builder as db
import disposal_builder as disp
import low_value_builder as lv
import purchase_builder as pb
import receive_issue_builder as rib
import report_builder as rb

app = Flask(__name__)
# behind nginx we're reverse-proxied under a subpath (e.g. /parcel/); honor
# X-Forwarded-Prefix (and the usual X-Forwarded-*) so url_for() builds correct links
app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1, x_prefix=1)


@app.errorhandler(pyodbc.Error)
def handle_db_error(err):
    app.logger.exception("database error: %s", err)
    return ("เชื่อมต่อฐานข้อมูลไม่สำเร็จหรือฐานข้อมูลตอบช้าเกินกำหนด กรุณารอสักครู่แล้วลองใหม่อีกครั้ง", 503,
            {"Content-Type": "text/plain; charset=utf-8"})


@app.route("/")
def index():
    return render_template("index.html", today=date.today().isoformat())


@app.route("/depreciation")
def depreciation_page():
    today = date.today()
    return render_template(
        "depreciation.html", today_year=today.year, today_month=today.month
    )


@app.route("/api/divisions")
def api_divisions():
    df = rb.list_divisions()
    return jsonify(df.to_dict(orient="records"))


@app.route("/api/depts")
def api_depts():
    division = request.args.get("division", "")
    if not division:
        return jsonify([])
    df = rb.list_depts(division)
    return jsonify(df.to_dict(orient="records"))


@app.route("/api/sections")
def api_sections():
    division = request.args.get("division", "")
    dept = request.args.get("dept", "")
    if not division or not dept:
        return jsonify([])
    df = rb.list_sections(division, dept)
    return jsonify(df.to_dict(orient="records"))


@app.route("/generate", methods=["POST"])
def generate():
    as_of_date = request.form.get("as_of_date") or date.today().isoformat()
    fiscal_year = request.form.get("fiscal_year") or ""
    fiscal_period = request.form.get("fiscal_period") or ""
    division = request.form.get("division") or None
    dept = request.form.get("dept") or None
    section = request.form.get("section") or None
    apply_depre_filter = request.form.get("apply_depre_filter") == "on"

    df = rb.fetch_asset_data(
        as_of_date,
        division=division,
        dept=dept,
        section=section,
        apply_depre_filter=apply_depre_filter,
    )

    if df.empty:
        return "ไม่พบรายการครุภัณฑ์ตามเงื่อนไขที่เลือก กรุณาลองเงื่อนไขอื่น", 400

    excel_bytes = rb.build_excel_bytes(df, fiscal_year, fiscal_period, as_of_date)

    filename = f"asset_annual_inspection_{as_of_date}.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/generate_land_building", methods=["POST"])
def generate_land_building():
    as_of_date = request.form.get("as_of_date") or date.today().isoformat()
    fiscal_year = request.form.get("fiscal_year") or ""
    fiscal_period = request.form.get("fiscal_period") or ""
    division = request.form.get("division") or None
    dept = request.form.get("dept") or None
    section = request.form.get("section") or None
    apply_depre_filter = request.form.get("apply_depre_filter") == "on"

    df = rb.fetch_asset_data(
        as_of_date,
        division=division,
        dept=dept,
        section=section,
        apply_depre_filter=apply_depre_filter,
        article_groups=rb.LAND_BUILDING_ARTICLE_GROUPS,
    )

    if df.empty:
        return "ไม่พบรายการครุภัณฑ์สิ่งก่อสร้าง ที่ดินและอาคารตามเงื่อนไขที่เลือก กรุณาลองเงื่อนไขอื่น", 400

    excel_bytes = rb.build_excel_bytes(
        df, fiscal_year, fiscal_period, as_of_date, title="บัญชีรายการครุภัณฑ์สิ่งก่อสร้าง ที่ดินและอาคาร"
    )

    filename = f"asset_land_building_{as_of_date}.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/low_value")
def low_value_page():
    return render_template("low_value.html", today=date.today().isoformat())


@app.route("/generate_low_value", methods=["POST"])
def generate_low_value():
    as_of_date = request.form.get("as_of_date") or date.today().isoformat()
    division = request.form.get("division") or None
    dept = request.form.get("dept") or None
    section = request.form.get("section") or None

    df = lv.fetch_low_value_data(as_of_date, division=division, dept=dept, section=section)
    if df.empty:
        return "ไม่พบครุภัณฑ์ต่ำกว่าเกณฑ์ตามเงื่อนไขที่เลือก กรุณาลองเงื่อนไขอื่น", 400

    excel_bytes = lv.build_excel_bytes(df, as_of_date)
    filename = f"low_value_assets_{as_of_date}.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/purchases")
def purchases_page():
    today = date.today()
    return render_template("purchases.html", today_year=today.year, today_month=today.month)


@app.route("/generate_purchases", methods=["POST"])
def generate_purchases():
    year = int(request.form.get("year"))
    month = int(request.form.get("month"))

    df = pb.fetch_purchase_data(year, month)
    if df.empty:
        return "ไม่พบรายการจัดซื้อในเดือนที่เลือก กรุณาลองเดือนอื่น", 400

    excel_bytes = pb.build_excel_bytes(df, year, month)
    filename = f"purchases_{year}-{month:02d}.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/generate_purchases_summary", methods=["POST"])
def generate_purchases_summary():
    year = int(request.form.get("year"))
    month = int(request.form.get("month"))

    df = pb.fetch_purchase_data(year, month)
    if df.empty:
        return "ไม่พบรายการจัดซื้อในเดือนที่เลือก กรุณาลองเดือนอื่น", 400

    excel_bytes = pb.build_summary_excel_bytes(df, year, month)
    filename = f"purchases_summary_{year}-{month:02d}.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/generate_purchases_sakor", methods=["POST"])
def generate_purchases_sakor():
    year = int(request.form.get("year"))
    month = int(request.form.get("month"))

    df = pb.fetch_purchase_data(year, month)
    if df.empty:
        return "ไม่พบรายการจัดซื้อในเดือนที่เลือก กรุณาลองเดือนอื่น", 400

    excel_bytes = pb.build_sakor_excel_bytes(df, year, month)
    filename = f"sakor1_{year}-{month:02d}.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/receive_issue")
def receive_issue_page():
    today = date.today()
    return render_template(
        "receive_issue.html", today_year=today.year, today_month=today.month,
        scopes=[(k, v[0]) for k, v in rib.MAIN_CATEGORY_FILTERS.items()],
    )


@app.route("/generate_receive_issue", methods=["POST"])
def generate_receive_issue():
    year = int(request.form.get("year"))
    month = int(request.form.get("month"))
    scope = request.form.get("scope") or "asset_material"
    scope_label, main_categories = rib.MAIN_CATEGORY_FILTERS.get(
        scope, rib.MAIN_CATEGORY_FILTERS["asset_material"])
    start_date = date(year, month, 1)
    end_date = (date(year + (month == 12), month % 12 + 1, 1) - timedelta(days=1))

    df = rib.fetch_receive_issue_data(start_date, end_date, main_categories)
    if df.empty:
        return "ไม่พบรายการรับ-จ่ายในเดือนที่เลือก กรุณาลองเดือนอื่น", 400

    items = rib.summarize_items(df)
    excel_bytes = rib.build_excel_bytes(items, start_date, end_date, scope_label)
    filename = f"receive_issue_{scope}_{year}-{month:02d}.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def _read_depre_form():
    """คืนทั้งเดือนที่ผู้ใช้เลือกจริง (สำหรับแสดงหัวกระดาษ) และเดือนที่ใช้ดึงข้อมูลจริง
    (ซึ่งอาจถอยไปเดือนก่อนหน้า ถ้าเดือนที่เลือกยังไม่มีค่าเสื่อมที่ปิดงวด เช่น เพิ่งขึ้นปีงบใหม่
    ต.ค. ระบบต้นทางยังไม่รันให้) - หัวกระดาษต้องโชว์เดือนที่ผู้ใช้เลือก ไม่ใช่เดือนที่ถอยไปจริง"""
    selected_year = int(request.form.get("year"))
    selected_month = int(request.form.get("month"))
    year, month = db.resolve_reportable_month(selected_year, selected_month)
    division = request.form.get("division") or None
    dept = request.form.get("dept") or None
    section = request.form.get("section") or None
    return selected_year, selected_month, year, month, division, dept, section


@app.route("/generate_depreciation_detail", methods=["POST"])
def generate_depreciation_detail():
    selected_year, selected_month, year, month, division, dept, section = _read_depre_form()
    df = db.fetch_depreciation_data(year, month, division=division, dept=dept, section=section)
    if df.empty:
        return "ไม่พบข้อมูลตามเงื่อนไขที่เลือก กรุณาลองเงื่อนไขอื่น", 400
    excel_bytes = db.build_detail_excel_bytes(df, selected_year, selected_month)
    filename = f"depre_detail_by_source_{year}-{month:02d}.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/generate_depreciation_summary", methods=["POST"])
def generate_depreciation_summary():
    selected_year, selected_month, year, month, division, dept, section = _read_depre_form()
    df = db.fetch_depreciation_data(year, month, division=division, dept=dept, section=section)
    if df.empty:
        return "ไม่พบข้อมูลตามเงื่อนไขที่เลือก กรุณาลองเงื่อนไขอื่น", 400
    excel_bytes = db.build_summary_excel_bytes(df, selected_year, selected_month)
    filename = f"depre_summary_by_division_{year}-{month:02d}.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/generate_depreciation_source_summary", methods=["POST"])
def generate_depreciation_source_summary():
    selected_year, selected_month, year, month, division, dept, section = _read_depre_form()
    df = db.fetch_depreciation_data(year, month, division=division, dept=dept, section=section)
    if df.empty:
        return "ไม่พบข้อมูลตามเงื่อนไขที่เลือก กรุณาลองเงื่อนไขอื่น", 400
    prev_year, prev_month = (year, month - 1) if month > 1 else (year - 1, 12)
    prev_year, prev_month = db.resolve_reportable_month(prev_year, prev_month)
    prev_df = db.fetch_depreciation_data(prev_year, prev_month, division=division, dept=dept, section=section)
    excel_bytes = db.build_source_summary_excel_bytes(df, selected_year, selected_month, prev_df=prev_df)
    filename = f"depre_source_summary_{year}-{month:02d}.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/disposal")
def disposal_page():
    return render_template("disposal.html")


@app.route("/generate_disposal", methods=["POST"])
def generate_disposal():
    division = request.form.get("division") or None
    dept = request.form.get("dept") or None
    section = request.form.get("section") or None

    df = disp.fetch_disposal_data(division=division, dept=dept, section=section)
    if df.empty:
        return "ไม่พบรายการตัดจำหน่ายตามเงื่อนไขที่เลือก กรุณาลองเงื่อนไขอื่น", 400

    excel_bytes = disp.build_excel_bytes(df)
    filename = "disposal_detail_all.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/generate_disposal_summary", methods=["POST"])
def generate_disposal_summary():
    division = request.form.get("division") or None
    dept = request.form.get("dept") or None
    section = request.form.get("section") or None

    df = disp.fetch_disposal_data(division=division, dept=dept, section=section)
    if df.empty:
        return "ไม่พบรายการตัดจำหน่ายตามเงื่อนไขที่เลือก กรุณาลองเงื่อนไขอื่น", 400

    excel_bytes = disp.build_source_summary_excel_bytes(df)
    filename = "disposal_source_summary_all.xlsx"
    return send_file(
        BytesIO(excel_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="127.0.0.1", port=port, debug=False)
