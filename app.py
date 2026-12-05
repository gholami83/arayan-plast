# -*- coding: utf-8 -*-

"""

اپ تحت وب پردازش گزارش تولید

نصب:

    pip install streamlit openpyxl

اجرا:

    streamlit run app.py



فایل ثابت «تعاریف_محصولات.json» باید کنار این فایل قرار داشته باشد.

"""

from pathlib import Path

from copy import copy

from io import BytesIO

import re

import json



import openpyxl

import streamlit as st

from openpyxl.formula.translate import Translator

from openpyxl.utils import get_column_letter



BASE_DIR = Path(__file__).resolve().parent



OUTPUT_SHEETS = [

    ("خروجی روز", "صبح1"),

    ("خروجی عصر", "عصر2"),

    ("خروجی شب", "شب3"),

]



st.set_page_config(page_title="سامانه هوشمند پردازش اکسل", page_icon="📊", layout="wide")

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Vazirmatn:wght@400;500;600;700;800&display=swap');
:root { --navy:#10243a; --blue:#1769aa; --teal:#0f766e; --ink:#172b4d; --muted:#64748b; }
html, body, [class*="css"] {font-family:'Vazirmatn',sans-serif; direction:rtl;}
.stApp {background:#f3f6fa;color:var(--ink);}
.block-container {max-width:1320px;padding-top:1.5rem;padding-bottom:3rem;}
header[data-testid="stHeader"] {background:transparent;}
.hero {position:relative;overflow:hidden;padding:34px 38px;border-radius:22px;background:linear-gradient(115deg,#10243a 0%,#173e63 58%,#176b78 100%);box-shadow:0 14px 34px rgba(16,36,58,.16);margin-bottom:24px;color:#fff;}
.hero:after {content:"";position:absolute;width:260px;height:260px;border:1px solid rgba(255,255,255,.12);border-radius:50%;left:-65px;top:-110px;box-shadow:0 0 0 28px rgba(255,255,255,.035),0 0 0 58px rgba(255,255,255,.025);}
.hero h1 {font-size:2rem;font-weight:800;margin:0 0 10px;color:#fff;}
.hero p {font-size:1rem;color:#dbeafe;margin:0;max-width:760px;line-height:2;}
.eyebrow {display:inline-flex;align-items:center;gap:8px;background:rgba(255,255,255,.12);border:1px solid rgba(255,255,255,.2);border-radius:999px;padding:6px 13px;font-size:.82rem;margin-bottom:14px;color:#e0f2fe;}
.section-title {font-size:1.08rem;font-weight:800;color:#17324d;margin:12px 0 4px;}
.section-sub {color:#64748b;font-size:.88rem;margin-bottom:14px;}
.panel {border:1px solid #e2e8f0;background:#fff;border-radius:18px;padding:22px;margin:14px 0;box-shadow:0 5px 18px rgba(15,40,70,.045);}
.panel h3 {color:#17324d;margin-top:0;font-weight:800;}
.small-muted {color:#64748b;font-size:.9rem;line-height:1.9;}
div[data-testid="stFileUploader"] {border:1.5px dashed #8db5d4;border-radius:16px;padding:15px;background:#f8fbff;}
div.stButton>button,div.stDownloadButton>button {border-radius:12px;min-height:3.15rem;font-weight:800;border:0;background:linear-gradient(90deg,#1769aa,#0f766e);color:white;box-shadow:0 5px 12px rgba(23,105,170,.16);}
div.stButton>button:hover,div.stDownloadButton>button:hover {border:0;color:white;filter:brightness(1.06);}
div[data-testid="stMetric"] {background:#fff;border:1px solid #e2e8f0;padding:15px;border-radius:15px;box-shadow:0 4px 14px rgba(15,40,70,.04);}
div[data-testid="stMetricLabel"] {color:#64748b;}
div[data-testid="stMetricValue"] {color:#17324d;font-weight:800;}
.stAlert {border-radius:12px;}
hr {border-color:#e2e8f0;}
footer {visibility:hidden;}
</style>
<div class="hero" dir="rtl">
  <div class="eyebrow">● سامانه سازمانی مدیریت گزارش تولید</div>
  <h1>مرکز هوشمند پردازش و کنترل گزارش‌ها</h1>
  <p>بارگذاری گزارش تولید و حذف ردیف‌های اضافی از خروجی شیفت‌ها، بدون تغییر قیمت‌گذاری.</p>
</div>
""", unsafe_allow_html=True)



def normalize_code(value):

    if value is None:

        return ""

    return str(value).strip().replace(" ", "").casefold()



def get_source_row(output_ws, row_num):

    """ردیف منبع را از فرمول ستون کد قطعه در ستون D پیدا می‌کند."""

    ref = output_ws.cell(row_num, 4).value

    if not isinstance(ref, str):

        return None, None

    match = re.match(r"^=?'?(.*?)'?!\$?C\$?(\d+)$", ref.strip())

    if not match:

        return None, None

    return match.group(1).strip(), int(match.group(2))



def copy_cell(source_cell, target_cell, target_coordinate):

    value = source_cell.value

    # فرمول‌های داخلی شیت (مثل H5*K5*L5) باید با جابه‌جایی ردیف تنظیم شوند.

    # فرمول‌های ارجاع‌دهنده به شیت ورودی دست‌نخورده می‌مانند تا ردیف منبع عوض نشود.

    if isinstance(value, str) and value.startswith("=") and "!" not in value:

        try:

            value = Translator(

                value, origin=source_cell.coordinate

            ).translate_formula(target_coordinate)

        except Exception:

            pass

    target_cell.value = value

    if source_cell.has_style:

        target_cell._style = copy(source_cell._style)

    if source_cell.number_format:

        target_cell.number_format = source_cell.number_format

    if source_cell.alignment:

        target_cell.alignment = copy(source_cell.alignment)

    if source_cell.protection:

        target_cell.protection = copy(source_cell.protection)

    if source_cell.hyperlink:

        target_cell._hyperlink = copy(source_cell.hyperlink)

    if source_cell.comment:

        target_cell.comment = copy(source_cell.comment)



def process_workbook(uploaded_bytes):

    wb = openpyxl.load_workbook(BytesIO(uploaded_bytes))

    report = {"kept": {}, "removed": {}, "missing_source": []}



    for output_name, _expected_input_name in OUTPUT_SHEETS:

        actual_name = next((name for name in wb.sheetnames if name.strip() == output_name), None)

        if actual_name is None:

            report["kept"][output_name] = 0

            report["removed"][output_name] = 0

            continue



        ws = wb[actual_name]

        first_data_row, last_data_row = 5, 28

        max_col = ws.max_column

        retained, removed_count, device_rows = [], 0, {}

        # ابتدا ردیف‌ها را می‌خوانیم تا ردیف‌های خالیِ تکراریِ
        # «دستگاه + کد محصول» را از ردیف اولشان تشخیص دهیم.
        row_info = []
        blank_pair_counts = {}

        for old_row in range(first_data_row, min(last_data_row, ws.max_row) + 1):
            source_sheet_name, input_row_num = get_source_row(ws, old_row)

            if source_sheet_name not in wb.sheetnames or input_row_num is None:
                report["missing_source"].append(f"{actual_name}، ردیف {old_row}")
                row_info.append((old_row, None, None, None, False))
                continue

            input_ws = wb[source_sheet_name]
            operator_value = input_ws.cell(input_row_num, 15).value
            stop_value = input_ws.cell(input_row_num, 18).value
            operator_blank = operator_value is None or str(operator_value).strip() == ""
            stop_blank = stop_value is None or str(stop_value).strip() == ""
            is_blank_row = operator_blank and stop_blank

            device_code = input_ws.cell(input_row_num, 2).value
            product_code = input_ws.cell(input_row_num, 3).value

            def clean_key(value):
                if value is None:
                    return ""
                return str(value).strip().casefold()

            pair_key = (clean_key(device_code), clean_key(product_code))
            if is_blank_row and pair_key[0] and pair_key[1]:
                blank_pair_counts[pair_key] = blank_pair_counts.get(pair_key, 0) + 1

            row_info.append((old_row, input_ws, input_row_num, device_code, is_blank_row, pair_key))

        seen_blank_pairs = set()

        for info in row_info:
            if len(info) == 5:
                old_row, input_ws, input_row_num, device_code, is_blank_row = info
                pair_key = None
            else:
                old_row, input_ws, input_row_num, device_code, is_blank_row, pair_key = info

            if input_ws is None:
                continue

            if is_blank_row:
                # از هر گروه تکراریِ دستگاه+محصول فقط اولین ردیف حفظ می‌شود.
                # ردیف‌های خالیِ بدون جفت تکراری همچنان حذف می‌شوند.
                if (not pair_key[0] or not pair_key[1]
                        or blank_pair_counts.get(pair_key, 0) < 2
                        or pair_key in seen_blank_pairs):
                    removed_count += 1
                    continue
                seen_blank_pairs.add(pair_key)

            snapshot = []

            for col_num in range(1, max_col + 1):

                cell = ws.cell(old_row, col_num)

                snapshot.append({

                    "value": cell.value,

                    "style": copy(cell._style) if cell.has_style else None,

                    "number_format": cell.number_format,

                    "alignment": copy(cell.alignment),

                    "protection": copy(cell.protection),

                    "hyperlink": copy(cell.hyperlink) if cell.hyperlink else None,

                    "comment": copy(cell.comment) if cell.comment else None,

                })



            new_row = first_data_row + len(retained)

            retained.append((old_row, snapshot))

            if device_code is not None and str(device_code).strip() not in ("", "بدون دستگاه"):

                key = str(int(device_code)) if isinstance(device_code, (int, float)) and float(device_code).is_integer() else str(device_code).strip()

                device_rows.setdefault(key, []).append(new_row)



        # Clear only the original data block; rows containing totals and summaries stay in place.

        for row_num in range(first_data_row, min(last_data_row, ws.max_row) + 1):

            for col_num in range(1, max_col + 1):

                cell = ws.cell(row_num, col_num)

                if cell.__class__.__name__ == "MergedCell":

                    continue

                cell.value = None

                cell._hyperlink = None

                cell.comment = None



        for new_row, (old_row, snapshot) in enumerate(retained, start=first_data_row):

            for col_num, saved in enumerate(snapshot, start=1):

                target = ws.cell(new_row, col_num)

                if target.__class__.__name__ == "MergedCell":

                    continue

                value = saved["value"]

                if isinstance(value, str) and value.startswith("=") and "!" not in value:

                    try:

                        value = Translator(value, origin=f"{get_column_letter(col_num)}{old_row}").translate_formula(

                            f"{get_column_letter(col_num)}{new_row}"

                        )

                    except Exception:

                        pass

                target.value = value

                if saved["style"] is not None:

                    target._style = copy(saved["style"])

                target.number_format = saved["number_format"]

                target.alignment = copy(saved["alignment"])

                target.protection = copy(saved["protection"])

                if saved["hyperlink"] :

                    target._hyperlink = copy(saved["hyperlink"])

                if saved["comment"] :

                    target.comment = copy(saved["comment"])






        # Physically remove unused data rows; this shifts the original totals/summary upward.

        kept_last_row = first_data_row + len(retained) - 1

        rows_to_delete = max(0, last_data_row - kept_last_row)

        if rows_to_delete:

            ws.delete_rows(kept_last_row + 1, rows_to_delete)



        # Update shift total formula after the data rows have been compacted.

        final_data_last = first_data_row + len(retained) - 1

        for row_num in range(first_data_row, ws.max_row + 1):

            for col_num in range(1, ws.max_column + 1):

                cell = ws.cell(row_num, col_num)

                if isinstance(cell.value, str) and "SUM(M5:M28)" in cell.value.replace("$", ""):

                    cell.value = f"=SUM(M{first_data_row}:M{max(first_data_row, final_data_last)})"



        # Refresh the existing machine summary table in-place.

        summary_header_row = None

        for row_num in range(1, ws.max_row + 1):

            if str(ws.cell(row_num, 2).value or "").strip() == "نام دستگاه":

                summary_header_row = row_num

                break

        if summary_header_row:

            summary_row = summary_header_row + 1

            while summary_row <= ws.max_row:

                device = ws.cell(summary_row, 2).value

                if not isinstance(device, (int, float)):

                    break

                device_key = str(int(device)) if float(device).is_integer() else str(device)

                rows = device_rows.get(device_key, [])

                if rows:

                    ws.cell(summary_row, 3).value = f"=SUM(G{rows[0]}:G{rows[-1]})"

                    ws.cell(summary_row, 4).value = f"=SUM(M{rows[0]}:M{rows[-1]})"

                else:

                    ws.cell(summary_row, 3).value = "=0"

                    ws.cell(summary_row, 4).value = "=0"

                ws.cell(summary_row, 7).value = f"=C{summary_row}-E{summary_row}"

                ws.cell(summary_row, 8).value = f"=D{summary_row}-F{summary_row}"

                for offset, col in enumerate((9, 10, 11)):

                    ws.cell(summary_row, col).value = f"=N{rows[offset]}" if offset < len(rows) else None

                ws.cell(summary_row, 12).value = f"=(D{summary_row}/F{summary_row})*100"

                summary_row += 1



        report["kept"][output_name] = len(retained)

        report["removed"][output_name] = removed_count



    try:

        wb.calculation.fullCalcOnLoad = True

        wb.calculation.forceFullCalc = True

        wb.calculation.calcMode = "auto"

    except Exception:

        pass



    output = BytesIO()

    wb.save(output)

    output.seek(0)

    return output.getvalue(), report



def workbook_sheet_names(uploaded_bytes):

    book = openpyxl.load_workbook(BytesIO(uploaded_bytes), read_only=True, data_only=False)

    names = list(book.sheetnames)

    book.close()

    return names



st.markdown('<div class="section-title" dir="rtl">۱. دریافت فایل گزارش</div><div class="section-sub" dir="rtl">فایل اکسل تولید را برای پردازش انتخاب کنید.</div><div class="panel" dir="rtl"><h3>بارگذاری گزارش تولید</h3><div class="small-muted">فایل گزارش اکسل را انتخاب کن تا فقط ردیف‌های اضافی از شیت‌های خروجی حذف شوند؛ سایر اطلاعات و محاسبات دست‌نخورده می‌مانند.</div></div>', unsafe_allow_html=True)



uploaded = st.file_uploader(

    "فایل گزارش اکسل را اینجا انتخاب کن",

    type=["xlsx", "xlsm"],

    accept_multiple_files=False,

    help="فرمت مجاز: Excel .xlsx یا .xlsm",

    key="production_report_upload",

)



if uploaded is None:

    st.info("هنوز فایلی انتخاب نشده است. فایل گزارش تولید را از کادر بالا انتخاب کن.")

else:

    file_bytes = uploaded.getvalue()

    a, b, c = st.columns([2, 1, 1])

    a.metric("نام فایل", uploaded.name)

    b.metric("حجم فایل", f"{len(file_bytes) / 1024:,.1f} KB")

    c.metric("وضعیت", "دریافت شد")

    try:

        names = workbook_sheet_names(file_bytes)

        output_names = [name for name in names if name.strip() in {x[0] for x in OUTPUT_SHEETS}]

        with st.expander("نمایش شیت‌های شناسایی‌شده"):

            st.write("، ".join(names))

        if not output_names:

            st.error("شیت‌های «خروجی روز»، «خروجی عصر» و «خروجی شب» در فایل پیدا نشدند. لطفاً فایل گزارش اصلی را انتخاب کن.")

        else:

            st.success("فایل اکسل معتبر است. شیت‌های خروجی شناسایی شدند: " + "، ".join(output_names))

            if st.button("🚀 شروع پردازش و ساخت فایل خروجی", type="primary", use_container_width=True):

                with st.spinner("در حال بررسی ردیف‌ها و حذف ردیف‌های اضافی..."):

                    result_bytes, result_report = process_workbook(file_bytes)

                st.session_state["result_bytes"] = result_bytes

                st.session_state["result_report"] = result_report

                st.success("پردازش تمام شد؛ فایل خروجی آماده دانلود است.")

    except Exception as exc:

        st.error(f"فایل انتخاب‌شده قابل خواندن نیست یا ساختار آن مشکل دارد: {exc}")



if "result_bytes" in st.session_state:

    report = st.session_state["result_report"]

    st.markdown('<div class="panel" dir="rtl"><h3>۳) نتیجه پردازش</h3><div class="small-muted">خلاصه تعداد ردیف‌های نگه‌داشته‌شده و حذف‌شده در هر شیفت</div></div>', unsafe_allow_html=True)

    cols = st.columns(3)

    for col, shift_name in zip(cols, ("خروجی روز", "خروجی عصر", "خروجی شب")):

        with col:

            st.markdown(f"**{shift_name}**")

            st.metric("ردیف باقی‌مانده", report["kept"].get(shift_name, 0))

            st.metric("ردیف حذف‌شده", report["removed"].get(shift_name, 0))

    if report["missing_source"] :

        st.warning("منبع این ردیف‌ها قابل تشخیص نبود: " + "، ".join(report["missing_source"]))

    st.download_button(

        "⬇️ دانلود فایل اکسل اصلاح‌شده",

        data=st.session_state["result_bytes"],

        file_name="گزارش_اصلاح_شده.xlsx",

        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",

        type="primary",

        use_container_width=True,

    )



st.markdown('<div class="small-muted" style="text-align:center;margin-top:28px" dir="rtl">پردازش روی همین کامپیوتر انجام می‌شود و فایل گزارش به سایت خارجی ارسال نمی‌شود.</div>', unsafe_allow_html=True)
