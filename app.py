# -*- coding: utf-8 -*-
# HOTFIX imports to avoid ModuleNotFoundError on Streamlit Cloud when folder layout differs
import io, os, sys
from typing import List, Dict, Tuple
import streamlit as st
import pandas as pd

# --- Robust local imports ---
try:
    from utils.parser import (
        normalize_product_name,
        detect_columns_by_name,
        parse_text_for_records,
        clean_quantity,
        try_parse_date,
        arabic_ui_css
    )
except ModuleNotFoundError:
    # Try relative path tricks
    HERE = os.path.dirname(__file__)
    sys.path.append(os.path.join(HERE, "utils"))
    try:
        from parser import (
            normalize_product_name,
            detect_columns_by_name,
            parse_text_for_records,
            clean_quantity,
            try_parse_date,
            arabic_ui_css
        )
    except ModuleNotFoundError:
        raise

# Optional libs
try:
    import pdfplumber
except Exception:
    pdfplumber = None

try:
    from pdf2image import convert_from_bytes
except Exception:
    convert_from_bytes = None

try:
    import pytesseract
    from PIL import Image
except Exception:
    pytesseract, Image = None, None

try:
    from docx import Document
except Exception:
    Document = None

st.set_page_config(page_title="قارئ فواتير المنتجات البترولية", page_icon="⛽", layout="wide")
st.markdown(arabic_ui_css(), unsafe_allow_html=True)
st.title("قارئ فواتير الشراء للمنتجات البترولية ⛽")
st.caption("نسخة Hotfix — معالجة مشكلة الاستيراد على Streamlit Cloud. يدعم OCR لملفات PDF والصور، وملفات Excel/CSV/Word.")

with st.sidebar:
    st.header("المدخلات")
    uploaded_files = st.file_uploader("ارفع ملفات الفواتير", type=["pdf","png","jpg","jpeg","xlsx","xls","csv","docx"], accept_multiple_files=True)
    st.write("---")
    st.subheader("إعدادات")
    force_ocr = st.toggle("إجبار OCR لملفات PDF", value=False)
    st.write("---")
    st.subheader("خريطة أسماء الأعمدة (للجدوال)")
    col_map = {
        "product": st.text_input("اسم عمود المنتج", value="product, المنتج, الصنف, description, item"),
        "qty": st.text_input("اسم عمود الكمية", value="qty, quantity, الكمية, كمية, qte"),
        "date": st.text_input("اسم عمود التاريخ", value="date, تاريخ, invoice date, purchase date"),
        "vendor": st.text_input("اسم عمود المورد/الناقل", value="vendor, supplier, المورد, الناقل, transporter"),
    }
    st.write("---")
    desired_filename = st.text_input("اسم ملف الإكسل للتنزيل", value="تجميعة_الفواتير.xlsx")

if not uploaded_files:
    st.info("ارفع الملفات من الشريط الجانبي. يدعم PDF/صور/Excel/CSV/Word.", icon="📄")
    st.stop()

def safe_read_excel(file):
    try:
        return pd.read_excel(file)
    except Exception:
        try:
            file.seek(0)
            return pd.read_csv(file)
        except Exception:
            return None

def extract_pdf(file_bytes: bytes, force_ocr: bool) -> Tuple[List[Dict], str]:
    recs: List[Dict] = []
    text_all = ""

    if pdfplumber is not None and not force_ocr:
        try:
            import pdfplumber as _pp
            with _pp.open(io.BytesIO(file_bytes)) as pdf:
                for page in pdf.pages:
                    try:
                        tables = page.extract_tables() or []
                    except Exception:
                        tables = []
                    for tbl in tables:
                        if not tbl or len(tbl) < 2:
                            continue
                        df = pd.DataFrame(tbl[1:], columns=tbl[0])
                        cols = detect_columns_by_name(df.columns.tolist())
                        if cols["product"] or cols["qty"]:
                            for _, row in df.iterrows():
                                product = normalize_product_name(str(row.get(cols["product"], "")))
                                qty = clean_quantity(row.get(cols["qty"], ""))
                                date_val = try_parse_date(row.get(cols["date"], ""))
                                vendor = str(row.get(cols["vendor"], "")).strip()
                                if product or qty is not None:
                                    recs.append({"المنتج": product, "الكمية": qty, "تاريخ الشراء": date_val, "الناقل/المورد": vendor})
                    try:
                        text_all += "\n" + (page.extract_text() or "")
                    except Exception:
                        pass
        except Exception:
            pass

    need_ocr = force_ocr or (len(recs)==0 and (not text_all.strip()))
    if need_ocr and convert_from_bytes is not None and pytesseract is not None:
        try:
            images = convert_from_bytes(file_bytes, dpi=300)
            for img in images:
                txt = pytesseract.image_to_string(img, lang="ara+eng")
                text_all += "\n" + txt
        except Exception:
            pass

    if text_all.strip():
        recs.extend(parse_text_for_records(text_all))

    return recs, text_all

def extract_image(file) -> List[Dict]:
    if pytesseract is None or Image is None:
        return []
    try:
        image = Image.open(file)
        text = pytesseract.image_to_string(image, lang="ara+eng")
        return parse_text_for_records(text)
    except Exception:
        return []

def extract_docx(file) -> List[Dict]:
    if Document is None:
        return []
    try:
        file.seek(0)
        doc = Document(file)
        # Tables
        import pandas as pd
        recs: List[Dict] = []
        for t in doc.tables:
            data = [[cell.text for cell in row.cells] for row in t.rows]
            if len(data) >= 2:
                df = pd.DataFrame(data[1:], columns=data[0])
                cols = detect_columns_by_name(df.columns.tolist())
                for _, row in df.iterrows():
                    product = normalize_product_name(str(row.get(cols["product"], "")))
                    qty = clean_quantity(row.get(cols["qty"], ""))
                    date_val = try_parse_date(row.get(cols["date"], ""))
                    vendor = str(row.get(cols["vendor"], "")).strip()
                    if product or qty is not None:
                        recs.append({"المنتج": product, "الكمية": qty, "تاريخ الشراء": date_val, "الناقل/المورد": vendor})
        # Fallback: paragraphs
        text = "\n".join([p.text for p in doc.paragraphs])
        recs.extend(parse_text_for_records(text))
        return recs
    except Exception:
        return []

def extract_tabular(df: pd.DataFrame, col_map) -> List[Dict]:
    cols = detect_columns_by_name(df.columns.tolist(), col_map_override=col_map)
    recs: List[Dict] = []
    for _, row in df.iterrows():
        product = normalize_product_name(str(row.get(cols["product"], "")))
        qty = clean_quantity(row.get(cols["qty"], ""))
        date_val = try_parse_date(row.get(cols["date"], ""))
        vendor = str(row.get(cols["vendor"], "")).strip()
        if product or qty is not None:
            recs.append({"المنتج": product, "الكمية": qty, "تاريخ الشراء": date_val, "الناقل/المورد": vendor})
    return recs

progress = st.progress(0.0, text="جاري التحليل...")
all_records: List[Dict] = []

for i, f in enumerate(uploaded_files, start=1):
    name = f.name.lower()
    suffix = os.path.splitext(name)[1]
    file_recs: List[Dict] = []

    if suffix in [".xlsx", ".xls", ".csv"]:
        df = safe_read_excel(f)
        if df is not None and not df.empty:
            file_recs = extract_tabular(df, col_map)
    elif suffix == ".pdf":
        file_bytes = f.read()
        recs, _ = extract_pdf(file_bytes, force_ocr=force_ocr)
        file_recs = recs
    elif suffix in [".png", ".jpg", ".jpeg"]:
        file_recs = extract_image(f)
    elif suffix == ".docx":
        file_recs = extract_docx(f)

    for r in file_recs:
        r["اسم الملف"] = f.name
    all_records.extend(file_recs)
    progress.progress(i/len(uploaded_files), text=f"تم تحليل {i}/{len(uploaded_files)}")

progress.empty()

if not all_records:
    st.error("لم يتم استخراج سجلات. جرّب تفعيل OCR للـPDF، أو تحديد خريطة الأعمدة للملفات الجدولية، أو ارفع صور أوضح.")
    st.stop()

df = pd.DataFrame(all_records, columns=["اسم الملف","المنتج","الكمية","تاريخ الشراء","الناقل/المورد"])
df["المنتج"] = df["المنتج"].fillna("").str.strip()
df["الناقل/المورد"] = df["الناقل/المورد"].fillna("").str.strip()
totals = df.groupby("المنتج", dropna=False, as_index=False)["الكمية"].sum().sort_values("المنتج")

st.success("تم الاستخراج بنجاح ✅")
c1, c2 = st.columns([3,2])
with c1:
    st.subheader("تفاصيل السجلات")
    st.dataframe(df, use_container_width=True, height=420)
with c2:
    st.subheader("إجمالي الكميات لكل منتج")
    st.dataframe(totals, use_container_width=True, height=420)

def to_excel_bytes(df_detail: pd.DataFrame, df_totals: pd.DataFrame) -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side
    from openpyxl.utils.dataframe import dataframe_to_rows
    bio = io.BytesIO()
    wb = Workbook()
    ws1 = wb.active; ws1.title="تفاصيل الفواتير"
    ws2 = wb.create_sheet("إجمالي المنتجات")
    def style_header(ws):
        bold = Font(name="Tahoma", size=12, bold=True)
        align = Alignment(horizontal="center", vertical="center")
        border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
        for c in ws[1]: c.font=bold; c.alignment=align; c.border=border
    def style_body(ws):
        align = Alignment(horizontal="right", vertical="center")
        border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
        for row in ws.iter_rows(min_row=2):
            for cell in row: cell.alignment=align; cell.border=border
    from openpyxl.utils.dataframe import dataframe_to_rows
    for r in dataframe_to_rows(df_detail, index=False, header=True): ws1.append(r)
    style_header(ws1); style_body(ws1)
    for r in dataframe_to_rows(df_totals, index=False, header=True): ws2.append(r)
    style_header(ws2); style_body(ws2)
    for ws in [ws1, ws2]:
        for col in ws.columns:
            max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(12, max_len+2), 50)
    wb.save(bio); bio.seek(0)
    return bio.read()

excel_bytes = to_excel_bytes(df, totals)
st.download_button("تنزيل ملف الإكسل النهائي", data=excel_bytes, file_name="تجميعة_الفواتير.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
st.caption("Hotfix: تم تحسين استيراد الوحدات. فعّل OCR عند الحاجة. يدعم الأرقام العربية والإنجليزية وتطبيع أسماء المنتجات.")
