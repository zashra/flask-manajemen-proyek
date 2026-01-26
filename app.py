from flask import Flask, render_template, request, send_file
import pandas as pd
import os

from docx import Document
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet

from openpyxl.utils import get_column_letter

app = Flask(__name__)

# ===============================
# PATH (AMAN UNTUK RAILWAY)
# ===============================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, "uploads", "excel")
OUTPUT_FOLDER = os.path.join(BASE_DIR, "uploads", "hasil_excel")
LAST_UPLOAD_FILE = os.path.join(BASE_DIR, "last_upload.txt")

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# ===============================
# FORMAT NOMINAL
# ===============================
def format_nominal(val):
    try:
        if pd.isna(val):
            return ""
        num = float(val)
        return f"{int(num):,}".replace(",", ".")
    except:
        return str(val)

# ===============================
# HALAMAN INDEX
# ===============================
@app.route("/")
def index():
    return render_template(
        "index.html",
        projects=[],
        message="Silakan upload file Excel untuk memulai"
    )

# ===============================
# UPLOAD EXCEL
# ===============================
@app.route("/upload", methods=["POST"])
def upload():
    file = request.files.get("file")
    if not file:
        return "File tidak ditemukan"

    path = os.path.join(UPLOAD_FOLDER, file.filename)
    file.save(path)

    # simpan path excel terakhir (AMAN DI RAILWAY)
    with open(LAST_UPLOAD_FILE, "w") as f:
        f.write(path)

    # deteksi header
    df_raw = pd.read_excel(path, header=None)

    header_row = None
    for i, row in df_raw.iterrows():
        if row.notna().sum() >= 2:
            header_row = i
            break

    if header_row is None:
        return "Header tidak ditemukan"

    df = pd.read_excel(path, header=header_row)

    # bersihkan data
    df = df.replace(r'^\s*$', pd.NA, regex=True)
    df = df.dropna(axis=1, how="all")
    df = df.loc[:, df.notna().sum() > 1]

    # cari kolom kode kegiatan
    kolom_kode = next(
        (
            col for col in df.columns
            if "kode kegiatan" in str(col).lower()
            or "kode keg" in str(col).lower()
        ),
        None
    )

    if kolom_kode is None:
        return "Kolom Kode Kegiatan tidak ditemukan"

    kode_list = (
        df[kolom_kode]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )

    return render_template(
        "index.html",
        projects=kode_list,
        message="Tidak ada proyek baru yang ditemukan" if not kode_list else None
    )

# ===============================
# EXPORT WORD
# ===============================
def buat_word(data, kode):
    path = os.path.join(OUTPUT_FOLDER, f"{kode}.docx")
    doc = Document()
    doc.add_heading(f"Data Kode Kegiatan: {kode}", 1)

    table = doc.add_table(rows=1, cols=len(data.columns))
    table.style = "Table Grid"

    for i, col in enumerate(data.columns):
        table.rows[0].cells[i].text = str(col)

    for _, row in data.iterrows():
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = format_nominal(val)

    doc.save(path)
    return path

# ===============================
# EXPORT PDF
# ===============================
def buat_pdf(data, kode):
    path = os.path.join(OUTPUT_FOLDER, f"{kode}.pdf")

    pdf = SimpleDocTemplate(
        path,
        pagesize=landscape(A4),
        leftMargin=20,
        rightMargin=20,
        topMargin=20,
        bottomMargin=20
    )

    styles = getSampleStyleSheet()
    style = styles["Normal"]
    style.fontSize = 8

    table_data = [[Paragraph(str(c), style) for c in data.columns]]

    for _, row in data.iterrows():
        table_data.append(
            [Paragraph(format_nominal(v), style) for v in row]
        )

    table = Table(table_data, repeatRows=1)
    table.setStyle(TableStyle([
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('BACKGROUND', (0,0), (-1,0), colors.lightgrey),
        ('VALIGN', (0,0), (-1,-1), 'TOP'),
    ]))

    title = Paragraph(f"Data Kode Kegiatan: {kode}", styles["Heading2"])
    pdf.build([title, table])

    return path

# ===============================
# DETAIL DATA (TANPA GLOBAL VARIABLE)
# ===============================
@app.route("/detail/<kode>")
def detail(kode):

    if not os.path.exists(LAST_UPLOAD_FILE):
        return "Data belum diupload. Silakan upload file Excel terlebih dahulu."

    with open(LAST_UPLOAD_FILE) as f:
        excel_path = f.read().strip()

    if not os.path.exists(excel_path):
        return "File Excel tidak ditemukan. Silakan upload ulang."

    # baca ulang excel
    df_raw = pd.read_excel(excel_path, header=None)

    header_row = None
    for i, row in df_raw.iterrows():
        if row.notna().sum() >= 2:
            header_row = i
            break

    if header_row is None:
        return "Header tidak ditemukan"

    df = pd.read_excel(excel_path, header=header_row)

    df = df.replace(r'^\s*$', pd.NA, regex=True)
    df = df.dropna(axis=1, how="all")
    df = df.loc[:, df.notna().sum() > 1]

    kolom_kode = next(
        (
            col for col in df.columns
            if "kode kegiatan" in str(col).lower()
            or "kode keg" in str(col).lower()
        ),
        None
    )

    if kolom_kode is None:
        return "Kolom Kode Kegiatan tidak ditemukan"

    data = df[df[kolom_kode].astype(str) == kode]

    if data.empty:
        return f"Data dengan kode {kode} tidak ditemukan"

    data = data.dropna(axis=1, how="all")

    # export excel
    excel_out = os.path.join(OUTPUT_FOLDER, f"{kode}.xlsx")

    with pd.ExcelWriter(excel_out, engine="openpyxl") as writer:
        data.to_excel(writer, index=False, sheet_name="Data")
        ws = writer.sheets["Data"]

        for idx, col in enumerate(data.columns, 1):
            max_len = max(
                data[col].astype(str).map(len).max(),
                len(str(col))
            )
            ws.column_dimensions[get_column_letter(idx)].width = max_len + 4

    word_path = buat_word(data, kode)
    pdf_path = buat_pdf(data, kode)

    return render_template(
        "detail.html",
        kode=kode,
        table=data.applymap(format_nominal).to_html(index=False),
        excel=os.path.basename(excel_out),
        word=os.path.basename(word_path),
        pdf=os.path.basename(pdf_path)
    )

# ===============================
# DOWNLOAD FILE
# ===============================
@app.route("/download/<filename>")
def download(filename):
    path = os.path.join(OUTPUT_FOLDER, filename)
    if os.path.exists(path):
        return send_file(path, as_attachment=True)
    return "File tidak ditemukan"

# ===============================
# RUN LOCAL
# ===============================
if __name__ == "__main__":
    app.run()
