# Klasifikasi SKDR Puskesmas

Aplikasi web dan script Python untuk mengklasifikasikan data kunjungan puskesmas
(dari SIMPUS) ke dalam kategori **SKDR** (Sistem Kewaspadaan Dini dan Respon)
berdasarkan kode ICD-10, lengkap dengan rekap per Poli, Pustu/Cabang,
Desa/Kelurahan, Jenis Kelamin, dan Kelompok Umur.

## 🌐 Aplikasi Web (`index.html`)

Aplikasi satu-file, jalan sepenuhnya di browser — tidak perlu instalasi,
tidak perlu server, dan **data tidak pernah dikirim ke mana pun** (semua
diproses lokal di perangkat pengguna).

**Cara pakai:**
1. Buka `index.html` di browser (dobel klik, atau lewat GitHub Pages jika
   diaktifkan — lihat bagian [Mengaktifkan GitHub Pages](#mengaktifkan-github-pages)).
2. Upload file Excel register/rekap kunjungan dari SIMPUS (`.xls` atau `.xlsx`).
3. Hasil klasifikasi & rekap langsung tampil di layar.
4. Klik **"Unduh hasil (.xlsx)"** untuk mengunduh file Excel lengkap
   (10 sheet: Data Register, Mapping SKDR, dan berbagai rekap).

Mendukung dua format ekspor SIMPUS:
- Format lama: satu sheet, satu file per hari
- Format baru: banyak sheet ("Page 1..N"), satu file untuk rentang tanggal

Parsernya mendeteksi kolom berdasarkan **pola data** (bukan posisi kolom
tetap), jadi cukup tahan kalau format ekspor SIMPUS berubah lagi di masa depan.

## 🐍 Script Python (`scripts/klasifikasi_icd10.py`)

Versi command-line dari logika yang sama, untuk yang lebih nyaman memakai
Python / ingin menjalankan otomatis secara berkala.

```bash
pip install pandas openpyxl xlrd --break-system-packages
python3 scripts/klasifikasi_icd10.py "nama_file_rekap.xlsx"
```

Hasil disimpan sebagai `<nama_file>_Klasifikasi_SKDR.xlsx` di folder yang sama.

## Kategori SKDR

Kategori dan pemetaan kode ICD-10 mengikuti daftar resmi SKDR (26 kategori:
Diare Akut, Malaria Konfirmasi, Suspek Dengue, Pneumonia, Suspek Campak, AFP,
ISPA, dan lainnya). Daftar lengkap ada di dalam kode (`SKDR_CATEGORIES`) baik
di `index.html` maupun `scripts/klasifikasi_icd10.py` — dan bisa diedit
langsung di sana kalau ada pembaruan kategori dari Kemenkes.

## Mengaktifkan GitHub Pages

Supaya aplikasi web bisa diakses lewat link (tanpa perlu download file dulu):

1. Buka repo ini di GitHub → **Settings** → **Pages**
2. Source: pilih branch `main`, folder `/ (root)`
3. Simpan — link aplikasi akan muncul dalam beberapa menit, formatnya:
   `https://<username>.github.io/<nama-repo>/`

## Struktur folder

```
.
├── index.html                  # Aplikasi web (buka langsung di browser)
├── scripts/
│   └── klasifikasi_icd10.py    # Versi Python (command-line)
└── README.md
```

## Privasi & keamanan data

- Aplikasi web memproses semua data **secara lokal di browser** — tidak ada
  data yang dikirim ke server manapun.
- Karena data kunjungan berisi informasi identitas pasien (nama, NIK), file
  hasil dan file mentah **tidak disertakan** dalam repository ini
  (lihat `.gitignore`). Jangan meng-commit file data pasien ke repository,
  terutama kalau repository-nya publik.

## Lisensi

MIT License — lihat [LICENSE](LICENSE).
