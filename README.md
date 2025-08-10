# قارئ فواتير المنتجات البترولية (مع OCR للـPDF) ⛽

- يدعم PDF/صور/Excel/CSV/Word.
- في حالة PDF الممسوح سكانر، يستخدم OCR تلقائيًا (`pdf2image` + `pytesseract`).

## تشغيل محليًا
```bash
pip install -r requirements.txt
streamlit run app.py
```

> OCR يتطلب تثبيت:
- **Tesseract OCR** (اختر Arabic + English)
- **Poppler** (Windows: نزّل حزمة Poppler وأضف مجلد `bin` إلى PATH)

## نشر على Streamlit Cloud
1) ارفع **محتوى** هذا المجلد إلى مستودع GitHub (مثلاً: iz13h/petroleum_invoice_reader).
2) من share.streamlit.io أنشئ تطبيقًا جديدًا وحدّد `app.py` كملف رئيسي.
3) أضف سرّ بيئي إذا احتجت مسار Tesseract/Poppler (عادة ليست مطلوبة على Cloud).
