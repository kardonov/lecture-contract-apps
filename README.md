# 📘 Lecture Contract Apps

Aplikasi web berbasis **Streamlit** untuk membuat, mengedit, dan mengunduh **Kontrak Perkuliahan** dalam format dokumen Word (`.docx`) secara otomatis. Aplikasi ini dirancang untuk memudahkan dosen dalam menyusun kontrak perkuliahan yang terstruktur dan profesional tanpa perlu mengedit dokumen Word secara manual.

---

## 🎯 Tujuan Proyek

Mempercepat proses pembuatan kontrak perkuliahan dengan menyediakan antarmuka berbasis web yang intuitif. Dosen cukup mengisi form di sidebar, melihat hasilnya secara langsung di preview, lalu mengunduh dokumen Word yang siap digunakan.

---

## ✨ Fitur Utama

- **Preview Real-time** — Setiap perubahan di sidebar langsung tercermin di tampilan utama tanpa perlu reload halaman.
- **11 Komponen Lengkap (A–K)** — Mencakup seluruh elemen standar kontrak perkuliahan.
- **Ekspor ke DOCX** — Generate dan unduh file `.docx` berformat rapi dengan satu klik.
- **Tabel Interaktif** — Materi perkuliahan, sistem penilaian, dan kriteria penilaian menggunakan format `Kolom1|Kolom2` yang konsisten dan mudah diedit.
- **Tanda Tangan Digital** — Kolom persetujuan untuk Ketua Kelas dan Dosen Pengampu.

---

## 🗂️ Komponen Dokumen

| Kode | Komponen |
|------|----------|
| A | Deskripsi Mata Kuliah |
| B | Capaian Pembelajaran Mata Kuliah (CPMK) |
| C | Materi Perkuliahan (Tabel Minggu \| Materi) |
| D | Metode Pembelajaran |
| E | Media dan Tools Pembelajaran |
| F | Sistem Penilaian (Tabel Komponen \| Bobot) |
| G | Kriteria Penilaian / Rubrik Skala 1–4 |
| H | Tata Tertib Perkuliahan |
| I | Ketentuan Project |
| J | Referensi (Utama & Pendukung) |
| K | Persetujuan & Tanda Tangan |

---

## 🛠️ Teknologi

| Library | Kegunaan |
|---------|----------|
| `streamlit` | Framework antarmuka web |
| `python-docx` | Generate file `.docx` |

---

## 📦 Instalasi

### 1. Clone atau download proyek ini

```bash
git clone https://github.com/username/LectureContractApps.git
cd LectureContractApps
```

### 2. (Opsional) Buat virtual environment

```bash
# Menggunakan conda
conda create -n lectureapp python=3.10 -y
conda activate lectureapp

# Atau menggunakan venv
python -m venv venv
venv\Scripts\activate        # Windows
source venv/bin/activate     # Mac/Linux
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

---

## ▶️ Menjalankan Aplikasi

```bash
streamlit run app.py
```

Aplikasi akan terbuka otomatis di browser pada alamat:
```
http://localhost:8501
```

---

## 📁 Struktur Proyek

```
LectureContractApps/
│
├── app.py               # File utama aplikasi Streamlit
├── requirements.txt     # Daftar dependencies
└── README.md            # Dokumentasi proyek
```

---

## 📝 Cara Penggunaan

1. **Jalankan aplikasi** dengan perintah `streamlit run app.py`.
2. **Edit konten** melalui panel sidebar di sebelah kiri — setiap komponen A–K tersedia dalam expander terpisah.
3. **Lihat preview** dokumen secara langsung di halaman utama.
4. **Unduh dokumen** dengan klik tombol **Generate & Unduh DOCX** di bagian bawah halaman.

### Format Input Tabel

Beberapa komponen menggunakan format `Nilai1|Nilai2` (dipisahkan tanda `|`):

| Komponen | Format |
|----------|--------|
| C. Materi Perkuliahan | `1\|Kontrak kuliah dan pengantar Machine Learning` |
| F. Sistem Penilaian | `Kehadiran\|10%` |
| G. Kriteria Penilaian | `4\|Memahami konsep secara lengkap...` |

---

## ⚠️ Catatan

- Pastikan `python-docx` terinstall dengan benar. Jika terjadi error `from docx import Document`, jalankan:
  ```bash
  pip install python-docx
  ```
- Aplikasi ini telah diuji pada **Python 3.10** dengan **Anaconda** di Windows.
- File DOCX yang dihasilkan kompatibel dengan Microsoft Word dan LibreOffice.

---

## 👤 Author

Dibuat sebagai alat bantu administrasi akademik untuk mempermudah penyusunan kontrak perkuliahan secara digital.
