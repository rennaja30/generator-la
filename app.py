import os
import json
import subprocess
import tempfile
import streamlit as st
from PIL import Image
from pydantic import BaseModel, Field
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pypdf import PdfReader

# --- HELPER AMBIL SECRET ---
def ambil_secret(key_name: str) -> str:
    try:
        return st.secrets.get(key_name, "")
    except Exception:
        return os.environ.get(key_name, "")

# --- SKEMA OUTPUT TERSTRUKTUR DARI GEMINI ---
class BagianLogika(BaseModel):
    urutan: int = Field(description="Nomor urut bagian (1, 2, 3, dst)")
    ymin: int = Field(description="Koordinat batas atas blok kode (skala 0-1000)")
    ymax: int = Field(description="Koordinat batas bawah blok kode (skala 0-1000)")
    penjelasan: str = Field(
        description="Penjelasan logika kode dalam 1 paragraf bahasa Indonesia formal bergaya laporan praktikum, diawali frasa seperti 'Pada bagian pertama ini program...', tanpa bullet points."
    )

class AnalisisListing(BaseModel):
    bagian_kode: list[BagianLogika]

# --- KONVERSI DOCX KE PDF (LIBREOFFICE) ---
def konversi_ke_pdf(docx_path: str, out_dir: str) -> str:
    subprocess.run(
        ["libreoffice", "--headless", "--convert-to", "pdf", docx_path, "--outdir", out_dir],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    nama_pdf = os.path.splitext(os.path.basename(docx_path))[0] + ".pdf"
    return os.path.join(out_dir, nama_pdf)

# --- ANALISIS & POTONG GAMBAR ---
def proses_logika_gambar(client, image_path: str, temp_dir: str, index_gambar: int):
    img = Image.open(image_path)
    width, height = img.size

    prompt = """
    Analisis screenshot kode program ini dan pecah menjadi beberapa bagian logis secara berurutan dari atas ke bawah 
    (misalnya: bagian package & import, deklarasi struct/variabel, masing-masing fungsi/handler, dan fungsi main).
    
    Untuk setiap bagian:
    1. Tentukan koordinat vertikal ymin dan ymax (skala 0 sampai 1000) yang melingkupi blok kode tersebut secara utuh.
    2. Tulis penjelasan alur logika blok kode tersebut dalam 1 paragraf mengalir berbahasa Indonesia formal 
       (awali dengan 'Pada bagian pertama ini program...', 'Pada bagian kedua ini program...', dst).
    """

    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=[img, prompt],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=AnalisisListing,
            temperature=0.2,
        ),
    )

    hasil = json.loads(response.text)
    daftar_potongan = []

    for item in hasil["bagian_kode"]:
        top = max(0, int((item["ymin"] / 1000) * height) - 12)
        bottom = min(height, int((item["ymax"] / 1000) * height) + 12)

        cropped_img = img.crop((0, top, width, bottom))
        crop_path = os.path.join(temp_dir, f"crop_{index_gambar}_{item['urutan']}.png")
        cropped_img.save(crop_path)

        daftar_potongan.append({
            "crop_path": crop_path,
            "penjelasan": item["penjelasan"]
        })

    return daftar_potongan

# --- GANTI PLACEHOLDER DI PARAGRAF & TABEL COVER ---
def replace_in_paragraph(paragraph, data_cover: dict):
    for key, val in data_cover.items():
        if key in paragraph.text:
            replaced = False
            for run in paragraph.runs:
                if key in run.text:
                    run.text = run.text.replace(key, str(val))
                    replaced = True
            if not replaced:
                paragraph.text = paragraph.text.replace(key, str(val))

def ganti_placeholder_cover(doc: Document, data_cover: dict):
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph, data_cover)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph, data_cover)

# --- SUSUN WORD & EXPORT PDF ---
def buat_laporan_pdf(api_key: str, data_cover: dict, file_listings: list, file_outputs: list):
    client = genai.Client(api_key=api_key)
    template_path = "template_la_siap.docx" if os.path.exists("template_la_siap.docx") else "template_la.docx"

    with tempfile.TemporaryDirectory() as temp_dir:
        doc = Document(template_path)
        style = doc.styles["Normal"]
        style.font.name = "Times New Roman"
        style.font.size = Pt(12)

        ganti_placeholder_cover(doc, data_cover)

        # Halaman LISTING
        doc.add_page_break()
        judul_listing = doc.add_paragraph("LISTING")
        judul_listing.alignment = WD_ALIGN_PARAGRAPH.CENTER
        judul_listing.runs[0].bold = True

        listing_paths = []
        for idx, uploaded_file in enumerate(file_listings):
            img_path = os.path.join(temp_dir, f"listing_{idx}.png")
            with open(img_path, "wb") as f:
                f.write(uploaded_file.getbuffer())
            listing_paths.append(img_path)

            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.add_run().add_picture(img_path, width=Inches(5.8))

        # Halaman LOGIKA
        doc.add_page_break()
        judul_logika = doc.add_paragraph("LOGIKA")
        judul_logika.alignment = WD_ALIGN_PARAGRAPH.CENTER
        judul_logika.runs[0].bold = True

        for idx, img_path in enumerate(listing_paths):
            potongan_list = proses_logika_gambar(client, img_path, temp_dir, idx)
            for bagian in potongan_list:
                p_crop = doc.add_paragraph()
                p_crop.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_crop.add_run().add_picture(bagian["crop_path"], width=Inches(5.5))

                p_teks = doc.add_paragraph(bagian["penjelasan"])
                p_teks.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        # Halaman OUTPUT
        doc.add_page_break()
        judul_output = doc.add_paragraph("OUTPUT")
        judul_output.alignment = WD_ALIGN_PARAGRAPH.CENTER
        judul_output.runs[0].bold = True

        for idx, uploaded_out in enumerate(file_outputs):
            out_path = os.path.join(temp_dir, f"output_{idx}.png")
            with open(out_path, "wb") as f:
                f.write(uploaded_out.getbuffer())

            p_out = doc.add_paragraph()
            p_out.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_out.add_run().add_picture(out_path, width=Inches(5.8))

        # Hitung Halaman Otomatis
        draft_docx = os.path.join(temp_dir, "draft.docx")
        doc.save(draft_docx)
        draft_pdf = konversi_ke_pdf(draft_docx, temp_dir)

        total_halaman = len(PdfReader(draft_pdf).pages)

        doc_final = Document(draft_docx)
        ganti_placeholder_cover(doc_final, {"{{JUMLAH_LEMBAR}}": str(total_halaman)})

        final_docx = os.path.join(temp_dir, "final.docx")
        doc_final.save(final_docx)
        final_pdf = konversi_ke_pdf(final_docx, temp_dir)

        with open(final_pdf, "rb") as f:
            return f.read(), total_halaman

# --- ANTARMUKA WEB & GERBANG PASSWORD ---
st.set_page_config(page_title="Generator Laporan Akhir", layout="centered")
st.title("Generator Laporan Akhir Praktikum")

server_password = ambil_secret("APP_PASSWORD")
if server_password:
    input_pass = st.text_input("Masukkan Password Akses Web", type="password")
    if input_pass != server_password:
        st.warning("Masukkan password yang benar untuk membuka generator.")
        st.stop()

server_api_key = ambil_secret("GEMINI_API_KEY")
if server_api_key:
    api_key = server_api_key
    st.caption("Status: Menggunakan API Key bawaan server.")
else:
    api_key = st.text_input(
        "Masukkan Gemini API Key Kamu (buat gratis di aistudio.google.com)",
        type="password"
    )

with st.form("form_laporan"):
    st.subheader("Data Cover Laporan")
    col1, col2 = st.columns(2)
    with col1:
        nama = st.text_input("Nama", value="Rendi Bagus Satria Utomo")
        npm = st.text_input("NPM", value="51425113")
        kelas = st.text_input("Kelas", value="2IA15")
        mata_praktikum = st.text_input("Mata Praktikum", value="Algoritma Pemrograman 3B")
        praktikum_ke = st.text_input("Praktikum ke-", value="4")
    with col2:
        tanggal = st.text_input("Tanggal", value="30 November 2026")
        materi = st.text_input("Materi", value="API SEDERHANA DENGAN FORMAT DATA JSON")
        ketua_asisten = st.text_input("Ketua Asisten", value="ALIFIA")
        nama_asisten = st.text_input("Nama Asisten (Opsional)", value="")

    st.divider()
    st.subheader("Upload Screenshot")
    file_listings = st.file_uploader(
        "Screenshot LISTING (bisa pilih banyak gambar sekaligus)",
        type=["png", "jpg", "jpeg"],
        accept_multiple_files=True
    )
    file_outputs = st.file_uploader(
        "Screenshot OUTPUT (bisa pilih banyak gambar sekaligus)",
        type=["png", "jpg", "jpeg"],
        accept_multiple_files=True
    )

    submit = st.form_submit_button("Generate Laporan PDF")

if submit:
    if not api_key:
        st.error("Gemini API Key wajib diisi.")
    elif not file_listings or not file_outputs:
        st.error("Gambar Listing dan Output belum di-upload.")
    else:
        with st.spinner("Sedang memotong kode, menyusun logika, dan menghitung halaman PDF..."):
            data_cover = {
                "{{NAMA}}": nama,
                "{{NPM}}": npm,
                "{{KELAS}}": kelas,
                "{{MATA_PRAKTIKUM}}": mata_praktikum,
                "{{PRAKTIKUM_KE}}": praktikum_ke,
                "{{TANGGAL}}": tanggal,
                "{{MATERI}}": materi,
                "{{KETUA_ASISTEN}}": ketua_asisten,
                "{{NAMA_ASISTEN}}": nama_asisten,
            }
            pdf_bytes, total_hal = buat_laporan_pdf(api_key, data_cover, file_listings, file_outputs)
            nama_depan = nama.split()[0] if nama.strip() else "Mahasiswa"
            st.success(f"Laporan selesai dibuat! Total halaman: {total_hal} lembar.")
            st.download_button(
                label="Download Laporan Akhir (.pdf)",
                data=pdf_bytes,
                file_name=f"LA{praktikum_ke}_{npm}_{nama_depan}.pdf",
                mime="application/pdf"
            )