import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io
import copy

st.set_page_config(page_title="Kontrak Perkuliahan", page_icon="📘", layout="wide")

# ── CSS ──────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    body { font-family: 'Times New Roman', serif; }
    .main-title {
        text-align: center; font-size: 22px; font-weight: bold;
        text-decoration: underline; margin-bottom: 20px; color: #1a1a1a;
    }
    .section-header {
        font-weight: bold; font-size: 15px; margin-top: 18px;
        margin-bottom: 6px; color: #1a1a1a;
    }
    .stTable thead tr th {
        background-color: #2c5282 !important; color: white !important;
        font-weight: bold;
    }
    .info-box {
        background: #f8f9fa; border: 1px solid #dee2e6;
        border-radius: 6px; padding: 16px; margin-bottom: 12px;
    }
    .bullet-item { margin-left: 24px; margin-bottom: 4px; }
    hr { border-top: 2px solid #2c5282; margin: 20px 0; }
    .signature-table { width: 100%; border-collapse: collapse; }
    .signature-table td {
        border: 1px solid #000; padding: 10px 14px;
        text-align: center; min-height: 80px;
    }
    .badge {
        display: inline-block; background: #2c5282; color: white;
        border-radius: 12px; padding: 2px 12px; font-size: 13px;
        font-weight: bold; margin-right: 6px;
    }
</style>
""", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════
#  STATE  – semua nilai form ada di sini
# ═══════════════════════════════════════════════════════════════════════════
defaults = {
    # Info mata kuliah
    "mata_kuliah":   "Machine Learning",
    "kode":          "MKBTI007",
    "semester":      "5",
    "sks":           "1 SKS Praktikum",
    "dosen":         "Dicka Y Kardono, M.Kom",
    "hari_jam":      "Menyesuaikan Jadwal Akademik",
    "ruang":         "Menyesuaikan Jadwal Akademik",
    # Deskripsi
    "deskripsi": (
        "Mata kuliah Machine Learning membahas konsep dasar pembelajaran mesin meliputi "
        "supervised learning, unsupervised learning, preprocessing data, evaluasi model, "
        "klasifikasi, regresi, clustering, serta implementasi algoritma machine learning "
        "menggunakan Python dan library pendukung seperti Scikit-Learn, Pandas, NumPy, dan Matplotlib."
    ),
    # CPMK (bullet)
    "cpmk": "\n".join([
        "Mahasiswa memahami konsep dasar machine learning dan alur pengolahan data.",
        "Mahasiswa mampu melakukan preprocessing dataset untuk kebutuhan machine learning.",
        "Mahasiswa mampu menerapkan algoritma supervised learning.",
        "Mahasiswa mampu menerapkan algoritma unsupervised learning.",
        "Mahasiswa mampu mengevaluasi performa model machine learning.",
        "Mahasiswa mampu membuat project machine learning berbasis studi kasus nyata.",
    ]),
    # Materi perkuliahan (16 minggu)
    "materi": "\n".join([
        "Kontrak kuliah dan pengantar Machine Learning",
        "Jenis-jenis Machine Learning",
        "Data preprocessing dan feature engineering",
        "Regresi Linear",
        "Logistic Regression",
        "Decision Tree dan Random Forest",
        "Evaluasi model machine learning",
        "ETS",
        "K-Nearest Neighbor (KNN)",
        "Support Vector Machine (SVM)",
        "Clustering K-Means",
        "Principal Component Analysis (PCA)",
        "Implementasi project machine learning",
        "Visualisasi dan interpretasi hasil",
        "Presentasi project",
        "EAS",
    ]),
    # Metode Pembelajaran
    "metode": "\n".join([
        "Ceramah dan diskusi",
        "Praktikum Python / Google Colab",
        "Project Based Learning",
        "Studi kasus dataset nyata",
        "Presentasi dan evaluasi project",
    ]),
    # Media & Tools
    "media": "\n".join([
        "Python",
        "Google Colab",
        "Jupyter Notebook",
        "Scikit-Learn",
        "Pandas",
        "NumPy",
        "Matplotlib / Seaborn",
        "Kaggle Dataset",
    ]),
    # Penilaian (komponen|bobot)
    "penilaian": "\n".join([
        "Kehadiran|10%",
        "Tugas Individu|20%",
        "Praktikum / Coding|20%",
        "Project Machine Learning|20%",
        "ETS|15%",
        "EAS|15%",
        "Total|100%",
    ]),
    # Kriteria Penilaian (skor|deskripsi)
    "kriteria": "\n".join([
        "4|Memahami konsep secara lengkap, implementasi benar, dan mampu menyelesaikan studi kasus kompleks",
        "3|Memahami konsep dengan baik namun terdapat sedikit kesalahan",
        "2|Memahami sebagian konsep namun implementasi masih kurang",
        "1|Tidak memahami konsep dan tidak mampu mengimplementasikan",
    ]),
    # Tata Tertib
    "tatib": "\n".join([
        "Mahasiswa wajib hadir minimal 75% dari total pertemuan.",
        "Keterlambatan maksimal 15 menit dari jadwal perkuliahan.",
        "Tugas dikumpulkan sesuai deadline yang ditentukan.",
        "Plagiarisme tugas maupun project tidak diperbolehkan.",
        "Mahasiswa wajib mengikuti ETS dan EAS.",
        "Selama praktikum mahasiswa wajib membawa laptop.",
        "Mahasiswa wajib aktif dalam diskusi dan presentasi project.",
    ]),
    # Ketentuan Project
    "ketentuan": "\n".join([
        "Project dikerjakan secara individu atau kelompok maksimal 3 mahasiswa.",
        "Dataset diperbolehkan menggunakan dataset publik (Kaggle/UCI Repository).",
        "Project minimal mencakup: preprocessing data, training model, evaluasi model, visualisasi hasil.",
        "Presentasi project dilakukan pada minggu ke-15.",
    ]),
    # Referensi
    "ref_utama": "\n".join([
        "Aurélien Géron – Hands-On Machine Learning with Scikit-Learn & TensorFlow",
        "Tom Mitchell – Machine Learning",
        "Ian Goodfellow – Deep Learning",
    ]),
    "ref_pendukung": "\n".join([
        "Dokumentasi Scikit-Learn",
        "Dokumentasi Pandas dan NumPy",
        "Kaggle Learn",
    ]),
    # Persetujuan
    "ketua_kelas": "",
    "persetujuan_text": (
        "Dengan mengikuti perkuliahan ini, mahasiswa dianggap memahami dan menyetujui seluruh "
        "aturan, sistem penilaian, dan mekanisme pembelajaran yang telah ditetapkan."
    ),
}

for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ═══════════════════════════════════════════════════════════════════════════
#  HELPERS
# ═══════════════════════════════════════════════════════════════════════════
def parse_lines(text):
    return [l.strip() for l in text.strip().splitlines() if l.strip()]

def parse_pairs(text, sep="|"):
    rows = []
    for line in parse_lines(text):
        parts = line.split(sep, 1)
        if len(parts) == 2:
            rows.append((parts[0].strip(), parts[1].strip()))
    return rows

def bullet_list(items):
    for item in items:
        st.markdown(f'<div class="bullet-item">• {item}</div>', unsafe_allow_html=True)

def section_title(letter, title):
    st.markdown(f'<div class="section-header"><span class="badge">{letter}</span>{title}</div>',
                unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════
#  SIDEBAR – EDIT MODE
# ═══════════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.header("⚙️ Edit Konten")
    st.caption("Ubah isi dokumen di sini, lalu klik **Perbarui Preview**.")

    with st.expander("📋 Info Mata Kuliah", expanded=False):
        st.session_state.mata_kuliah = st.text_input("Mata Kuliah", st.session_state.mata_kuliah)
        st.session_state.kode        = st.text_input("Kode", st.session_state.kode)
        st.session_state.semester    = st.text_input("Semester", st.session_state.semester)
        st.session_state.sks         = st.text_input("SKS", st.session_state.sks)
        st.session_state.dosen       = st.text_input("Dosen Pengampu", st.session_state.dosen)
        st.session_state.hari_jam    = st.text_input("Hari / Jam", st.session_state.hari_jam)
        st.session_state.ruang       = st.text_input("Ruang", st.session_state.ruang)

    with st.expander("A. Deskripsi", expanded=False):
        st.session_state.deskripsi = st.text_area("Deskripsi", st.session_state.deskripsi, height=150)

    with st.expander("B. CPMK", expanded=False):
        st.session_state.cpmk = st.text_area("CPMK (1 baris = 1 poin)", st.session_state.cpmk, height=160)

    with st.expander("C. Materi Perkuliahan", expanded=False):
        st.session_state.materi = st.text_area(
            "Materi (16 baris, urut Minggu 1–16)", st.session_state.materi, height=280)

    with st.expander("D. Metode Pembelajaran", expanded=False):
        st.session_state.metode = st.text_area("Metode (1 baris = 1 poin)", st.session_state.metode, height=130)

    with st.expander("E. Media & Tools", expanded=False):
        st.session_state.media = st.text_area("Media (1 baris = 1 poin)", st.session_state.media, height=170)

    with st.expander("F. Sistem Penilaian", expanded=False):
        st.session_state.penilaian = st.text_area(
            "Format: Komponen|Bobot", st.session_state.penilaian, height=180)

    with st.expander("G. Kriteria Penilaian", expanded=False):
        st.session_state.kriteria = st.text_area(
            "Format: Skor|Deskripsi", st.session_state.kriteria, height=130)

    with st.expander("H. Tata Tertib", expanded=False):
        st.session_state.tatib = st.text_area("Tata Tertib (1 baris = 1 poin)", st.session_state.tatib, height=180)

    with st.expander("I. Ketentuan Project", expanded=False):
        st.session_state.ketentuan = st.text_area(
            "Ketentuan (1 baris = 1 poin)", st.session_state.ketentuan, height=130)

    with st.expander("J. Referensi", expanded=False):
        st.session_state.ref_utama     = st.text_area("Referensi Utama", st.session_state.ref_utama, height=100)
        st.session_state.ref_pendukung = st.text_area("Referensi Pendukung", st.session_state.ref_pendukung, height=100)

    with st.expander("K. Persetujuan", expanded=False):
        st.session_state.ketua_kelas      = st.text_input("Nama Ketua Kelas", st.session_state.ketua_kelas)
        st.session_state.persetujuan_text = st.text_area(
            "Teks Persetujuan", st.session_state.persetujuan_text, height=100)

# ═══════════════════════════════════════════════════════════════════════════
#  PREVIEW
# ═══════════════════════════════════════════════════════════════════════════
st.markdown('<div class="main-title">KONTRAK PERKULIAHAN</div>', unsafe_allow_html=True)

# ── Tabel Info ───────────────────────────────────────────────────────────
info_rows = [
    ("Mata Kuliah",   st.session_state.mata_kuliah),
    ("Kode Mata Kuliah", st.session_state.kode),
    ("Semester",      st.session_state.semester),
    ("SKS",           st.session_state.sks),
    ("Dosen Pengampu",st.session_state.dosen),
    ("Hari / Jam",    st.session_state.hari_jam),
    ("Ruang",         st.session_state.ruang),
]
table_html = '<table style="width:100%;border-collapse:collapse;margin-bottom:18px;">'
table_html += '<tr><th style="background:#2c5282;color:#fff;padding:8px 12px;border:1px solid #aaa;width:35%">Komponen</th>'
table_html += '<th style="background:#2c5282;color:#fff;padding:8px 12px;border:1px solid #aaa;">Keterangan</th></tr>'
for k, v in info_rows:
    table_html += f'<tr><td style="padding:7px 12px;border:1px solid #ccc;font-weight:bold;">{k}</td>'
    table_html += f'<td style="padding:7px 12px;border:1px solid #ccc;">{v}</td></tr>'
table_html += "</table>"
st.markdown(table_html, unsafe_allow_html=True)
st.markdown("<hr>", unsafe_allow_html=True)

# ── A. Deskripsi ─────────────────────────────────────────────────────────
section_title("A", "DESKRIPSI MATA KULIAH")
st.markdown(f'<div class="info-box">{st.session_state.deskripsi}</div>', unsafe_allow_html=True)

# ── B. CPMK ──────────────────────────────────────────────────────────────
section_title("B", "CAPAIAN PEMBELAJARAN MATA KULIAH (CPMK)")
bullet_list(parse_lines(st.session_state.cpmk))

st.markdown("<hr>", unsafe_allow_html=True)

# ── C. Materi Perkuliahan ─────────────────────────────────────────────────
section_title("C", "MATERI PERKULIAHAN")
materi_items = parse_lines(st.session_state.materi)
materi_html = '<table style="width:100%;border-collapse:collapse;margin-bottom:10px;">'
materi_html += '<tr><th style="background:#2c5282;color:#fff;padding:7px 12px;border:1px solid #aaa;width:18%">Minggu</th>'
materi_html += '<th style="background:#2c5282;color:#fff;padding:7px 12px;border:1px solid #aaa;">Materi</th></tr>'
for i, m in enumerate(materi_items, 1):
    bg = "#f0f4f8" if i % 2 == 0 else "#ffffff"
    materi_html += f'<tr style="background:{bg}"><td style="padding:7px 12px;border:1px solid #ccc;text-align:center;font-weight:bold;">{i}</td>'
    materi_html += f'<td style="padding:7px 12px;border:1px solid #ccc;">{m}</td></tr>'
materi_html += "</table>"
st.markdown(materi_html, unsafe_allow_html=True)

# ── D. Metode ────────────────────────────────────────────────────────────
section_title("D", "METODE PEMBELAJARAN")
bullet_list(parse_lines(st.session_state.metode))

st.markdown("<hr>", unsafe_allow_html=True)

# ── E. Media ─────────────────────────────────────────────────────────────
section_title("E", "MEDIA DAN TOOLS PEMBELAJARAN")
bullet_list(parse_lines(st.session_state.media))

st.markdown("<hr>", unsafe_allow_html=True)

# ── F. Sistem Penilaian ───────────────────────────────────────────────────
section_title("F", "SISTEM PENILAIAN")
penilaian_pairs = parse_pairs(st.session_state.penilaian)
pen_html = '<table style="width:100%;border-collapse:collapse;margin-bottom:10px;">'
pen_html += '<tr><th style="background:#2c5282;color:#fff;padding:7px 12px;border:1px solid #aaa;">Komponen Penilaian</th>'
pen_html += '<th style="background:#2c5282;color:#fff;padding:7px 12px;border:1px solid #aaa;width:20%">Bobot</th></tr>'
for i, (k, v) in enumerate(penilaian_pairs):
    bg = "#f0f4f8" if i % 2 == 0 else "#ffffff"
    bold = "font-weight:bold;" if k.lower() == "total" else ""
    pen_html += f'<tr style="background:{bg}"><td style="padding:7px 12px;border:1px solid #ccc;{bold}">{k}</td>'
    pen_html += f'<td style="padding:7px 12px;border:1px solid #ccc;text-align:center;{bold}">{v}</td></tr>'
pen_html += "</table>"
st.markdown(pen_html, unsafe_allow_html=True)

# ── G. Kriteria Penilaian ─────────────────────────────────────────────────
section_title("G", "KRITERIA PENILAIAN")
st.markdown('<div style="font-weight:bold;margin-bottom:4px;">Rubrik Penilaian (Skala 1–4)</div>', unsafe_allow_html=True)
kriteria_pairs = parse_pairs(st.session_state.kriteria)
krit_html = '<table style="width:100%;border-collapse:collapse;margin-bottom:10px;">'
krit_html += '<tr><th style="background:#2c5282;color:#fff;padding:7px 12px;border:1px solid #aaa;width:12%">Skor</th>'
krit_html += '<th style="background:#2c5282;color:#fff;padding:7px 12px;border:1px solid #aaa;">Deskripsi</th></tr>'
for i, (s, d) in enumerate(kriteria_pairs):
    bg = "#f0f4f8" if i % 2 == 0 else "#ffffff"
    krit_html += f'<tr style="background:{bg}"><td style="padding:7px 12px;border:1px solid #ccc;text-align:center;font-weight:bold;">{s}</td>'
    krit_html += f'<td style="padding:7px 12px;border:1px solid #ccc;">{d}</td></tr>'
krit_html += "</table>"
st.markdown(krit_html, unsafe_allow_html=True)

st.markdown("<hr>", unsafe_allow_html=True)

# ── H. Tata Tertib ────────────────────────────────────────────────────────
section_title("H", "TATA TERTIB PERKULIAHAN")
bullet_list(parse_lines(st.session_state.tatib))

st.markdown("<hr>", unsafe_allow_html=True)

# ── I. Ketentuan Project ──────────────────────────────────────────────────
section_title("I", "KETENTUAN PROJECT")
bullet_list(parse_lines(st.session_state.ketentuan))

st.markdown("<hr>", unsafe_allow_html=True)

# ── J. Referensi ─────────────────────────────────────────────────────────
section_title("J", "REFERENSI")
st.markdown('<div style="font-weight:bold;margin:6px 0 2px 0;">Utama</div>', unsafe_allow_html=True)
bullet_list(parse_lines(st.session_state.ref_utama))
st.markdown('<div style="font-weight:bold;margin:10px 0 2px 0;">Pendukung</div>', unsafe_allow_html=True)
bullet_list(parse_lines(st.session_state.ref_pendukung))

st.markdown("<hr>", unsafe_allow_html=True)

# ── K. Persetujuan ────────────────────────────────────────────────────────
section_title("K", "PERSETUJUAN KONTRAK PERKULIAHAN")
st.markdown(f'<div class="info-box">{st.session_state.persetujuan_text}</div>', unsafe_allow_html=True)

sign_html = '''
<table class="signature-table" style="width:100%;border-collapse:collapse;margin-top:16px;">
  <tr>
    <th style="background:#2c5282;color:#fff;padding:8px;border:1px solid #aaa;text-align:center;">Ketua Kelas</th>
    <th style="background:#2c5282;color:#fff;padding:8px;border:1px solid #aaa;text-align:center;">Dosen Pengampu</th>
  </tr>
  <tr>
    <td style="height:80px;padding:10px;border:1px solid #ccc;text-align:center;vertical-align:bottom;">
      ''' + (f'<strong>{st.session_state.ketua_kelas}</strong>' if st.session_state.ketua_kelas else "&nbsp;") + '''
    </td>
    <td style="height:80px;padding:10px;border:1px solid #ccc;text-align:center;vertical-align:bottom;">
      <strong>''' + st.session_state.dosen + '''</strong>
    </td>
  </tr>
</table>
'''
st.markdown(sign_html, unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════
#  DOWNLOAD DOCX
# ═══════════════════════════════════════════════════════════════════════════
st.markdown("<hr>", unsafe_allow_html=True)
st.subheader("⬇️ Unduh Dokumen")

def set_cell_bg(cell, hex_color):
    """Set background color of a table cell."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def add_bold_cell(cell, text, font_size=11, color="FFFFFF", bg=None, align=WD_ALIGN_PARAGRAPH.LEFT):
    para = cell.paragraphs[0]
    para.alignment = align
    run = para.add_run(text)
    run.bold = True
    run.font.size = Pt(font_size)
    run.font.color.rgb = RGBColor.from_string(color)
    if bg:
        set_cell_bg(cell, bg)

def add_cell(cell, text, font_size=11, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
    para = cell.paragraphs[0]
    para.alignment = align
    run = para.add_run(text)
    run.bold = bold
    run.font.size = Pt(font_size)

def build_docx():
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin    = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin   = Cm(3)
        section.right_margin  = Cm(2.5)

    # Title
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_para.add_run("KONTRAK PERKULIAHAN")
    title_run.bold = True
    title_run.underline = True
    title_run.font.size = Pt(14)
    doc.add_paragraph()

    HEADER_BG = "2c5282"

    # ── Info Table ──────────────────────────────────────────────────────
    info_data = [
        ("Mata Kuliah",    st.session_state.mata_kuliah),
        ("Kode Mata Kuliah", st.session_state.kode),
        ("Semester",       st.session_state.semester),
        ("SKS",            st.session_state.sks),
        ("Dosen Pengampu", st.session_state.dosen),
        ("Hari / Jam",     st.session_state.hari_jam),
        ("Ruang",          st.session_state.ruang),
    ]
    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = "Table Grid"
    hdr = tbl.rows[0].cells
    add_bold_cell(hdr[0], "Komponen",   bg=HEADER_BG)
    add_bold_cell(hdr[1], "Keterangan", bg=HEADER_BG)
    for k, v in info_data:
        row = tbl.add_row().cells
        add_cell(row[0], k, bold=True)
        add_cell(row[1], v)
    doc.add_paragraph()

    def add_section(letter, title):
        p = doc.add_paragraph()
        run = p.add_run(f"{letter}. {title}")
        run.bold = True
        run.font.size = Pt(12)

    def add_bullets(text):
        for line in parse_lines(text):
            p = doc.add_paragraph(style="List Bullet")
            p.add_run(line).font.size = Pt(11)

    # A. Deskripsi
    add_section("A", "DESKRIPSI MATA KULIAH")
    p = doc.add_paragraph(st.session_state.deskripsi)
    p.runs[0].font.size = Pt(11)

    # B. CPMK
    add_section("B", "CAPAIAN PEMBELAJARAN MATA KULIAH (CPMK)")
    add_bullets(st.session_state.cpmk)

    # C. Materi
    doc.add_paragraph()
    add_section("C", "MATERI PERKULIAHAN")
    materi_items = parse_lines(st.session_state.materi)
    tbl2 = doc.add_table(rows=1, cols=2)
    tbl2.style = "Table Grid"
    h2 = tbl2.rows[0].cells
    add_bold_cell(h2[0], "Minggu", bg=HEADER_BG, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_bold_cell(h2[1], "Materi", bg=HEADER_BG)
    for i, m in enumerate(materi_items, 1):
        row = tbl2.add_row().cells
        add_cell(row[0], str(i), align=WD_ALIGN_PARAGRAPH.CENTER)
        add_cell(row[1], m)
    doc.add_paragraph()

    # D. Metode
    add_section("D", "METODE PEMBELAJARAN")
    add_bullets(st.session_state.metode)

    # E. Media
    doc.add_paragraph()
    add_section("E", "MEDIA DAN TOOLS PEMBELAJARAN")
    add_bullets(st.session_state.media)

    # F. Sistem Penilaian
    doc.add_paragraph()
    add_section("F", "SISTEM PENILAIAN")
    penilaian_pairs = parse_pairs(st.session_state.penilaian)
    tbl3 = doc.add_table(rows=1, cols=2)
    tbl3.style = "Table Grid"
    h3 = tbl3.rows[0].cells
    add_bold_cell(h3[0], "Komponen Penilaian", bg=HEADER_BG)
    add_bold_cell(h3[1], "Bobot",              bg=HEADER_BG, align=WD_ALIGN_PARAGRAPH.CENTER)
    for k, v in penilaian_pairs:
        is_total = k.lower() == "total"
        row = tbl3.add_row().cells
        add_cell(row[0], k, bold=is_total)
        add_cell(row[1], v, bold=is_total, align=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()

    # G. Kriteria
    add_section("G", "KRITERIA PENILAIAN")
    p = doc.add_paragraph()
    p.add_run("Rubrik Penilaian (Skala 1–4)").bold = True
    kriteria_pairs = parse_pairs(st.session_state.kriteria)
    tbl4 = doc.add_table(rows=1, cols=2)
    tbl4.style = "Table Grid"
    h4 = tbl4.rows[0].cells
    add_bold_cell(h4[0], "Skor",      bg=HEADER_BG, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_bold_cell(h4[1], "Deskripsi", bg=HEADER_BG)
    for s, d in kriteria_pairs:
        row = tbl4.add_row().cells
        add_cell(row[0], s, align=WD_ALIGN_PARAGRAPH.CENTER, bold=True)
        add_cell(row[1], d)
    doc.add_paragraph()

    # H. Tata Tertib
    add_section("H", "TATA TERTIB PERKULIAHAN")
    add_bullets(st.session_state.tatib)

    # I. Ketentuan Project
    doc.add_paragraph()
    add_section("I", "KETENTUAN PROJECT")
    add_bullets(st.session_state.ketentuan)

    # J. Referensi
    doc.add_paragraph()
    add_section("J", "REFERENSI")
    p = doc.add_paragraph()
    p.add_run("Utama").bold = True
    add_bullets(st.session_state.ref_utama)
    p2 = doc.add_paragraph()
    p2.add_run("Pendukung").bold = True
    add_bullets(st.session_state.ref_pendukung)

    # K. Persetujuan
    doc.add_paragraph()
    add_section("K", "PERSETUJUAN KONTRAK PERKULIAHAN")
    p = doc.add_paragraph(st.session_state.persetujuan_text)
    p.runs[0].font.size = Pt(11)
    doc.add_paragraph()
    tbl5 = doc.add_table(rows=2, cols=2)
    tbl5.style = "Table Grid"
    h5 = tbl5.rows[0].cells
    add_bold_cell(h5[0], "Ketua Kelas",   bg=HEADER_BG, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_bold_cell(h5[1], "Dosen Pengampu",bg=HEADER_BG, align=WD_ALIGN_PARAGRAPH.CENTER)
    sig = tbl5.rows[1].cells
    # Spacer rows for signature
    ketua_text = st.session_state.ketua_kelas if st.session_state.ketua_kelas else "\n\n\n"
    add_cell(sig[0], ketua_text,               align=WD_ALIGN_PARAGRAPH.CENTER)
    add_cell(sig[1], st.session_state.dosen,   align=WD_ALIGN_PARAGRAPH.CENTER, bold=True)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

if st.button("📄 Generate & Unduh DOCX", type="primary"):
    docx_buf = build_docx()
    filename = f"Kontrak_Perkuliahan_{st.session_state.mata_kuliah.replace(' ', '_')}.docx"
    st.download_button(
        label="⬇️ Klik untuk mengunduh file DOCX",
        data=docx_buf,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    st.success("✅ Dokumen berhasil dibuat! Klik tombol di atas untuk mengunduh.")
