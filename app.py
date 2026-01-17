from flask import Flask, render_template, request, send_file
import pandas as pd
import os

from docx import Document
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib import colors

app = Flask(__name__)

# ===============================
# PATH
# ===============================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, "uploads", "excel")
DOC_FOLDER = os.path.join(BASE_DIR, "uploads", "dokumen")
OUTPUT_FOLDER = os.path.join(BASE_DIR, "uploads", "hasil_excel")

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(DOC_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

df_global = None
kolom_kode = None
kolom_dokumen = None

# ===============================
# INDEX
# ===============================
@app.route("/")
def index():
    return render_template("index.html", projects=[])

# ===============================
# UPLOAD EXCEL
# ===============================
@app.route("/upload", methods=["POST"])
def upload():
    global df_global, kolom_kode, kolom_dokumen

    file = request.files.get("file")
    if not file:
        return "File tidak ditemukan"

    path = os.path.join(UPLOAD_FOLDER, file.filename)
    file.save(path)

    # deteksi header
    df_raw = pd.read_excel(path, header=None)
    header_row = None
    for i, row in df_raw.iterrows():
        if any("kode" in str(cell).lower() for cell in row):
            header_row = i
            break

    df = pd.read_excel(path, header=header_row)

    # 🔥 HAPUS KOLOM KOSONG
    df = df.replace(r'^\s*$', pd.NA, regex=True)
    df = df.dropna(axis=1, how="all")

    # cari kolom kode kegiatan
    for col in df.columns:
        if "kode keg" in col.lower() or "kode kegiatan" in col.lower():
            kolom_kode = col
            break

    if kolom_kode is None:
        return "Kolom Kode Kegiatan tidak ditemukan"

    # cari kolom dokumen (opsional)
    for col in df.columns:
        if "dokumen" in col.lower() or "lampiran" in col.lower():
            kolom_dokumen = col
            break

    df_global = df

    kode_list = (
        df[kolom_kode]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )

    return render_template("index.html", projects=kode_list)

# ===============================
# EXPORT WORD
# ===============================
def buat_word(data, kode):
    path = os.path.join(OUTPUT_FOLDER, f"{kode}.docx")
    doc = Document()
    doc.add_heading(f"Data Kode Kegiatan: {kode}", 1)

    table = doc.add_table(rows=1, cols=len(data.columns))
    for i, col in enumerate(data.columns):
        table.rows[0].cells[i].text = col

    for _, row in data.iterrows():
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = str(val)

    doc.save(path)
    return path

# ===============================
# EXPORT PDF
# ===============================
def buat_pdf(data, kode):
    path = os.path.join(OUTPUT_FOLDER, f"{kode}.pdf")
    
    pdf = SimpleDocTemplate(
        path,
        pagesize=landscape(A4),   # 🔥 LANDSCAPE
        rightMargin=20,
        leftMargin=20,
        topMargin=20,
        bottomMargin=20
    )
    
    table_data = [list(data.columns)] + data.values.tolist()
    table = Table(table_data)
    table.setStyle(TableStyle([
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('BACKGROUND', (0,0), (-1,0), colors.lightgrey),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('FONTSIZE', (0,0), (-1,-1), 8),  # font kecil biar muat
    ]))

    pdf.build([
        Paragraph(f"<b>Data Kode Kegiatan: {kode}</b>", None),
        table
    ])

    return path
# ===============================
# DETAIL
# ===============================
@app.route("/detail/<kode>")
def detail(kode):
    data = df_global[df_global[kolom_kode].astype(str) == kode]

    excel_path = os.path.join(OUTPUT_FOLDER, f"{kode}.xlsx")
    data.to_excel(excel_path, index=False)

    word_path = buat_word(data, kode)
    pdf_path = buat_pdf(data, kode)

    dokumen = []
    if kolom_dokumen:
        dokumen = (
            data[kolom_dokumen]
            .dropna()
            .astype(str)
            .unique()
            .tolist()
        )

    return render_template(
        "detail.html",
        kode=kode,
        table=data.to_html(index=False),
        excel=os.path.basename(excel_path),
        word=os.path.basename(word_path),
        pdf=os.path.basename(pdf_path),
        dokumen=dokumen
    )

# ===============================
# DOWNLOAD
# ===============================
@app.route("/download/<filename>")
def download(filename):
    for folder in [OUTPUT_FOLDER, DOC_FOLDER, UPLOAD_FOLDER]:
        path = os.path.join(folder, filename)
        if os.path.exists(path):
            return send_file(path, as_attachment=True)
    return "File tidak ditemukan", 404

# ===============================
# RUN (SIAP HOSTING)
# ===============================
if __name__ == "__main__":
    app.run(debug=True)