#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
========================================================================
 KLASIFIKASI KUNJUNGAN PUSKESMAS - SKDR + ANALISIS DESA/JK/UMUR
 (Untuk format Register SIMPUS terbaru: multi-sheet "Page 1..N")
========================================================================
Script ini otomatis:
  1. Membaca file rekap SIMPUS (.xlsx dengan banyak sheet "Page 1..N")
  2. Mengekstrak data kunjungan memakai deteksi POLA (bukan posisi kolom
     tetap), supaya tetap tahan kalau format kolomnya bergeser lagi:
       - Kode ICD-10 (diawali '#', pola huruf+2digit)
       - Terapi/tindakan (diawali '#', bukan pola ICD-10)
       - Umur & Jenis kelamin (pola "angka-angka / L atau P")
       - Alamat (mengandung kata "RT" sebagai kata utuh)
       - Poli (pola "... / L atau B" di akhir teks, bukan diawali angka)
       - Cara bayar (JKN/BAYAR/BPJS/UMUM/GRATIS)
       - Identitas pasien (teks dengan >=2 tanda "/")
       - Tanggal & Cabang/Pustu (baris "Tanggal : ... # Cabang : ...")
  3. Mengklasifikasikan kode ICD-10 ke kategori SKDR resmi
  4. Mengelompokkan Desa/Kelurahan, Jenis Kelamin, dan Kelompok Umur
  5. Menghasilkan file Excel dengan beberapa sheet analisis (lihat di bawah)

CARA PAKAI:
  python3 klasifikasi_icd10_v3.py "nama_file_rekap.xlsx"

  Jika nama file tidak disebutkan, script mencari otomatis file .xlsx
  pertama di folder yang sama (selain file hasil).

  Hasil disimpan sebagai: <nama_file_asal>_Klasifikasi_SKDR.xlsx

SHEET YANG DIHASILKAN:
  - Data Register        : seluruh data kunjungan + kategori SKDR
  - Mapping SKDR          : tabel referensi kode -> kategori
  - Rekap Kategori SKDR   : jumlah kasus per kategori SKDR
  - Rekap per Desa        : jumlah kasus per desa/kelurahan
  - Rekap per Jenis Kelamin
  - Rekap per Kelompok Umur
  - Rekap per Poli
  - Rekap per Pustu
  - SKDR x Desa           : tabel silang kategori SKDR vs desa (untuk
                             melihat sebaran/klaster kasus per wilayah)

KEBUTUHAN LIBRARY:
  pip install pandas openpyxl --break-system-packages
========================================================================
"""

import sys
import re
import glob
import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FONT_NAME = "Arial"
CARA_BAYAR_SET = {"JKN", "BAYAR", "UMUM", "BPJS", "GRATIS"}

# ------------------------------------------------------------------
# 1. KATEGORI SKDR RESMI (edit / tambah di sini kalau perlu)
# ------------------------------------------------------------------
SKDR_CATEGORIES = [
    ("A", "Diare Akut", "", ["A02", "A04", "A08", "A09"]),
    ("B", "Malaria Konfirmasi", "", ["B50", "B51", "B52", "B53", "B54"]),
    ("C", "Suspek Dengue", "", ["A90", "A91"]),
    ("D", "Pneumonia", "", ["J12", "J13", "J14", "J15", "J16", "J17", "J18"]),
    ("E", "Diare Berdarah", "", ["A03", "A06"]),
    ("F", "Suspek Demam Tifoid", "", ["A01"]),
    ("G", "Sindrom Jaundis Akut", "", ["R17", "A95", "B15", "B17"]),
    ("H", "Suspek Chikungunya", "", ["A92.0"]),
    ("J", "Suspek Flu Burung pada Manusia",
     "Tanyakan riwayat kontak dengan unggas sakit/mati mendadak atau produk unggas dalam 7 hari terakhir",
     ["J09"]),
    ("K", "Suspek Campak", "",
     ["A02.9", "A27", "A32", "A38", "A39", "A51.3", "A51.4", "A69.2", "A75.2", "A77",
      "A90", "B00", "B05", "B06", "B08.2", "B16", "B20", "B27.9", "B34.0", "B34.3",
      "B38", "J15.7", "M30.3", "R50.2"]),
    ("L", "Kasus Observasi Difteri", "", ["A36"]),
    ("M", "Suspek Pertussis", "", ["A37"]),
    ("N", "AFP (Acute Flaccid Paralysis / Lumpuh Layu Mendadak)",
     "Hanya dilaporkan untuk kasus pada anak usia di bawah 15 tahun",
     ["A80", "G54", "G56", "G57", "G61.0", "G61.8", "G62", "G63.0", "G70.0", "G70.1",
      "G71.0", "G72.3", "G73.4", "G73.5", "G73.6", "G73.7", "G81.0", "G82.0", "G82.3",
      "G83.0", "G83.1", "G83.2"]),
    ("P", "Kasus GHPR (Gigitan Hewan Penular Rabies)", "",
     ["A82", "W54", "W55", "Z20.3"]),
    ("Q", "Suspek Antraks", "", ["A22"]),
    ("R", "Suspek Leptospirosis", "", ["A27"]),
    ("S", "Suspek Kolera", "", ["A00"]),
    ("U", "Suspek Meningitis/Ensefalitis", "",
     ["A20.3", "A83", "A84", "A85", "A86", "A87", "A88", "A89",
      "G00", "G01", "G02", "G03", "G04", "G05", "G06", "G07"]),
    ("U2", "Japanese Encephalitis", "", ["A83"]),
    ("V", "Suspek Tetanus Neonatorum", "", ["A33"]),
    ("W", "Suspek Tetanus", "", ["A35"]),
    ("Y", "ILI (Influenza Like Illness)", "", ["J09", "J10", "J11"]),
    ("Z", "Suspek HFMD (Hand, Foot, and Mouth Disease)", "", ["B08.4"]),
    ("AA", "ISPA", "",
     ["J00", "J01", "J02", "J03", "J04", "J05", "J06", "J20", "J21", "J22"]),
    ("AC", "COVID-19 Konfirmasi", "", ["U07.1"]),
]

# Kelompok umur standar surveilans puskesmas
AGE_BINS = [
    (0, 0, "< 1 Tahun"), (1, 4, "1-4 Tahun"), (5, 9, "5-9 Tahun"),
    (10, 14, "10-14 Tahun"), (15, 19, "15-19 Tahun"), (20, 44, "20-44 Tahun"),
    (45, 54, "45-54 Tahun"), (55, 59, "55-59 Tahun"), (60, 69, "60-69 Tahun"),
    (70, 999, "\u2265 70 Tahun"),
]


def age_group(umur):
    if umur is None or (isinstance(umur, float) and pd.isna(umur)):
        return "Tidak Diketahui"
    for lo, hi, label in AGE_BINS:
        if lo <= umur <= hi:
            return label
    return "Tidak Diketahui"


def build_flat_mapping():
    by_code = {}
    for letter, name, note, codes in SKDR_CATEGORIES:
        for code in codes:
            code = code.strip().upper()
            entry = by_code.setdefault(code, {"kategori": [], "huruf": [], "catatan": []})
            if name not in entry["kategori"]:
                entry["kategori"].append(name)
            if letter not in entry["huruf"]:
                entry["huruf"].append(letter)
            if note and note not in entry["catatan"]:
                entry["catatan"].append(note)
    rows = []
    for code, v in by_code.items():
        rows.append({"kode": code, "kategori": "; ".join(v["kategori"]),
                     "huruf": ", ".join(v["huruf"]), "catatan": " | ".join(v["catatan"])})
    rows.sort(key=lambda r: r["kode"])
    return rows


def classify(kode, flat_map):
    if not kode:
        return "Belum Termasuk Kategori SKDR"
    kode = kode.strip().upper()
    if kode in flat_map:
        return flat_map[kode]
    prefix = kode[:3]
    if prefix in flat_map:
        return flat_map[prefix]
    return "Belum Termasuk Kategori SKDR"


# ------------------------------------------------------------------
# 2. PARSING BERBASIS POLA (tahan terhadap pergeseran kolom)
# ------------------------------------------------------------------
def parse_workbook(path) -> pd.DataFrame:
    xls = pd.ExcelFile(path)
    rows = []
    current_tanggal = ""
    current_cabang = ""
    no = 1

    for sheet_name in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
        for _, r in df.iterrows():
            cells = [(i, str(v).strip()) for i, v in enumerate(r) if pd.notna(v) and str(v).strip() != ""]
            if not cells:
                continue
            row_text = " ".join(v for _, v in cells)

            control_matched = False
            for _, val in cells:
                m = re.match(r"^Tanggal\s*:\s*(.+?)\s*#\s*Cabang\s*:\s*(.+)$", val)
                if m:
                    current_tanggal, current_cabang = m.group(1).strip(), m.group(2).strip()
                    control_matched = True
                    break
                m2 = re.match(r"^Cabang\s*:\s*(.+)$", val)
                if m2:
                    current_cabang = m2.group(1).strip()
                    control_matched = True
                    break
                m3 = re.match(r"^Tanggal\s*:\s*(.+)$", val)
                if m3:
                    current_tanggal = m3.group(1).strip()
                    control_matched = True
                    break
            if control_matched:
                continue
            if "Jumlah Kunjungan" in row_text or "REGISTER KUNJUNGAN" in row_text or "PUSKESMAS" in row_text:
                continue

            f = {"ident": "", "alamat": "", "umur_jk": "", "poli": "",
                 "cara_bayar": "", "kode_icd": "", "terapi": "", "dokter": ""}

            for _, val in cells:
                if not f["kode_icd"] and re.match(r"^#\s*[A-Z]\d{2}", val):
                    f["kode_icd"] = val.lstrip("#").strip().upper()
                elif val.startswith("#"):
                    f["terapi"] = val.lstrip("#").strip()
                elif re.match(r"^\d{1,3}-\d{1,2}\s*/\s*[LP]$", val):
                    f["umur_jk"] = val
                elif re.search(r"\bRT\b", val) and "/" in val:
                    f["alamat"] = val
                elif val.upper() in CARA_BAYAR_SET:
                    f["cara_bayar"] = val
                elif re.match(r"^(?!\d).+\s*/\s*[LB]$", val):
                    f["poli"] = val
                elif val.count("/") >= 2:
                    f["ident"] = val
                else:
                    f["dokter"] = val

            if not f["kode_icd"]:
                continue

            parts = [p.strip() for p in f["ident"].split("/")]
            nama = parts[0] if len(parts) > 0 else ""
            no_rm = parts[1] if len(parts) > 1 else ""
            nik = parts[2] if len(parts) > 2 else ""

            am = re.match(r"^(.*?)\s*RT\b", f["alamat"])
            desa = (am.group(1).strip() if am else f["alamat"]).upper()
            if desa.lower() in ("null", "", "none", "data kosong"):
                desa = "Tidak Diketahui"

            um = re.match(r"^(\d{1,3})-(\d{1,2})\s*/\s*([LP])$", f["umur_jk"])
            umur_tahun = int(um.group(1)) if um else None
            jk = {"L": "Laki-laki", "P": "Perempuan"}.get(um.group(3) if um else "", "")

            pm = re.match(r"^(.+?)\s*/\s*([LB])$", f["poli"])
            poli = pm.group(1).strip() if pm else f["poli"]
            status_kunjungan = {"L": "Lama", "B": "Baru"}.get(pm.group(2), "") if pm else ""

            rows.append({
                "No": no, "Nama Pasien": nama, "No. RM": no_rm, "NIK": nik,
                "Tanggal": current_tanggal, "Pustu/Cabang": current_cabang,
                "Desa/Kelurahan": desa, "Umur (Tahun)": umur_tahun,
                "Kelompok Umur": age_group(umur_tahun), "Jenis Kelamin": jk,
                "Poli": poli, "Status Kunjungan": status_kunjungan,
                "Cara Bayar": f["cara_bayar"], "Kode ICD-10": f["kode_icd"],
                "Terapi/Tindakan": f["terapi"], "Petugas": f["dokter"],
            })
            no += 1

    return pd.DataFrame(rows)


# ------------------------------------------------------------------
# 3. MEMBANGUN FILE EXCEL HASIL
# ------------------------------------------------------------------
def build_output(df: pd.DataFrame, out_path: str):
    mapping_rows = build_flat_mapping()
    flat_map = {m["kode"]: m["kategori"] for m in mapping_rows}
    df = df.copy()
    df["Kategori SKDR"] = df["Kode ICD-10"].apply(lambda k: classify(k, flat_map))

    header_font = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    normal_font = Font(name=FONT_NAME, size=10)
    bold_font = Font(name=FONT_NAME, size=10, bold=True)
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    wb = Workbook()

    def style_header(ws, ncols, row=1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=row, column=c)
            cell.font, cell.fill, cell.alignment, cell.border = header_font, header_fill, center, border

    def write_count_table(ws, title_cols, series, extra_total=True):
        ws.append(title_cols)
        style_header(ws, len(title_cols))
        counts = series.value_counts()
        total = 0
        for i, (val, cnt) in enumerate(counts.items(), start=2):
            ws.cell(row=i, column=1, value=str(val)).font = normal_font
            ws.cell(row=i, column=2, value=int(cnt)).font = normal_font
            for c in (1, 2):
                ws.cell(row=i, column=c).border = border
            ws.cell(row=i, column=1).alignment = left
            ws.cell(row=i, column=2).alignment = center
            total += cnt
        if extra_total:
            r = len(counts) + 2
            ws.cell(row=r, column=1, value="TOTAL").font = bold_font
            ws.cell(row=r, column=2, value=int(total)).font = bold_font
        ws.column_dimensions["A"].width = 34
        ws.column_dimensions["B"].width = 14
        ws.freeze_panes = "A2"

    # ---- Sheet 1: Data Register ----
    ws = wb.active
    ws.title = "Data Register"
    cols = ["No", "Nama Pasien", "No. RM", "NIK", "Tanggal", "Pustu/Cabang",
            "Desa/Kelurahan", "Umur (Tahun)", "Kelompok Umur", "Jenis Kelamin",
            "Poli", "Status Kunjungan", "Cara Bayar", "Kode ICD-10", "Kategori SKDR",
            "Terapi/Tindakan", "Petugas"]
    ws.append(cols)
    style_header(ws, len(cols))
    for i, row in df.iterrows():
        r = i + 2
        values = [row[c] if c in row else "" for c in
                  ["No", "Nama Pasien", "No. RM", "NIK", "Tanggal", "Pustu/Cabang",
                   "Desa/Kelurahan", "Umur (Tahun)", "Kelompok Umur", "Jenis Kelamin",
                   "Poli", "Status Kunjungan", "Cara Bayar", "Kode ICD-10", "Kategori SKDR",
                   "Terapi/Tindakan", "Petugas"]]
        for c, val in enumerate(values, start=1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.font, cell.border = normal_font, border
            cell.alignment = left if c in (2, 3, 4, 16, 17) else center
    widths = [5, 24, 14, 18, 13, 12, 16, 9, 12, 12, 14, 12, 10, 12, 34, 16, 20]
    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A2"

    # ---- Sheet 2: Mapping SKDR ----
    ws2 = wb.create_sheet("Mapping SKDR")
    ws2.append(["Kode ICD-10", "Kategori SKDR", "Kode Huruf SKDR", "Catatan Klinis"])
    style_header(ws2, 4)
    for i, m in enumerate(mapping_rows, start=2):
        ws2.cell(row=i, column=1, value=m["kode"]).font = normal_font
        ws2.cell(row=i, column=2, value=m["kategori"]).font = normal_font
        ws2.cell(row=i, column=3, value=m["huruf"]).font = normal_font
        ws2.cell(row=i, column=4, value=m["catatan"]).font = normal_font
        for c in (1, 2, 3, 4):
            ws2.cell(row=i, column=c).border = border
        ws2.cell(row=i, column=1).alignment = center
        ws2.cell(row=i, column=2).alignment = left
        ws2.cell(row=i, column=3).alignment = center
        ws2.cell(row=i, column=4).alignment = left
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 46
    ws2.column_dimensions["C"].width = 14
    ws2.column_dimensions["D"].width = 55
    ws2.freeze_panes = "A2"

    # ---- Sheet 3: Rekap Kategori SKDR ----
    ws3 = wb.create_sheet("Rekap Kategori SKDR")
    ws3.append(["Kategori SKDR", "Jumlah Kasus"])
    style_header(ws3, 2)
    seen = set()
    cat_names = []
    for _, name, _, _ in SKDR_CATEGORIES:
        if name not in seen:
            seen.add(name)
            cat_names.append(name)
    total_hits = 0
    for i, name in enumerate(cat_names, start=2):
        cnt = int(df["Kategori SKDR"].str.contains(re.escape(name), regex=True).sum())
        ws3.cell(row=i, column=1, value=name).font = normal_font
        ws3.cell(row=i, column=2, value=cnt).font = normal_font
        ws3.cell(row=i, column=1).border = border
        ws3.cell(row=i, column=2).border = border
        ws3.cell(row=i, column=1).alignment = left
        ws3.cell(row=i, column=2).alignment = center
    ws3.column_dimensions["A"].width = 46
    ws3.column_dimensions["B"].width = 14
    ws3.freeze_panes = "A2"

    # ---- Sheet 4: Rekap per Desa ----
    ws4 = wb.create_sheet("Rekap per Desa")
    write_count_table(ws4, ["Desa/Kelurahan", "Jumlah Kasus"], df["Desa/Kelurahan"])

    # ---- Sheet 5: Rekap per Jenis Kelamin ----
    ws5 = wb.create_sheet("Rekap per Jenis Kelamin")
    write_count_table(ws5, ["Jenis Kelamin", "Jumlah Kasus"], df["Jenis Kelamin"])

    # ---- Sheet 6: Rekap per Kelompok Umur ----
    ws6 = wb.create_sheet("Rekap per Kelompok Umur")
    order = [b[2] for b in AGE_BINS] + ["Tidak Diketahui"]
    ws6.append(["Kelompok Umur", "Jumlah Kasus"])
    style_header(ws6, 2)
    vc = df["Kelompok Umur"].value_counts()
    total = 0
    for i, label in enumerate(order, start=2):
        cnt = int(vc.get(label, 0))
        total += cnt
        ws6.cell(row=i, column=1, value=label).font = normal_font
        ws6.cell(row=i, column=2, value=cnt).font = normal_font
        ws6.cell(row=i, column=1).border = border
        ws6.cell(row=i, column=2).border = border
        ws6.cell(row=i, column=1).alignment = left
        ws6.cell(row=i, column=2).alignment = center
    r = len(order) + 2
    ws6.cell(row=r, column=1, value="TOTAL").font = bold_font
    ws6.cell(row=r, column=2, value=total).font = bold_font
    ws6.column_dimensions["A"].width = 20
    ws6.column_dimensions["B"].width = 14
    ws6.freeze_panes = "A2"

    # ---- Sheet 7: Rekap per Poli ----
    ws7 = wb.create_sheet("Rekap per Poli")
    write_count_table(ws7, ["Poli", "Jumlah Kasus"], df["Poli"])

    # ---- Sheet 8: Rekap per Pustu ----
    ws8 = wb.create_sheet("Rekap per Pustu")
    write_count_table(ws8, ["Pustu/Cabang", "Jumlah Kasus"], df["Pustu/Cabang"])

    # ---- Sheet 9: Tabel silang SKDR x Desa (untuk analisis sebaran wilayah) ----
    ws9 = wb.create_sheet("SKDR x Desa")
    hit_df = df[df["Kategori SKDR"] != "Belum Termasuk Kategori SKDR"]
    desa_list = sorted(df["Desa/Kelurahan"].unique())
    active_cats = [c for c in cat_names if hit_df["Kategori SKDR"].str.contains(re.escape(c), regex=True).any()]
    ws9.cell(row=1, column=1, value="Kategori SKDR").font = header_font
    ws9.cell(row=1, column=1).fill = header_fill
    ws9.cell(row=1, column=1).border = border
    ws9.cell(row=1, column=1).alignment = center
    for j, desa in enumerate(desa_list, start=2):
        cell = ws9.cell(row=1, column=j, value=desa)
        cell.font, cell.fill, cell.alignment, cell.border = header_font, header_fill, center, border
    tot_col = len(desa_list) + 2
    cell = ws9.cell(row=1, column=tot_col, value="TOTAL")
    cell.font, cell.fill, cell.alignment, cell.border = header_font, header_fill, center, border

    for i, cat in enumerate(active_cats, start=2):
        ws9.cell(row=i, column=1, value=cat).font = normal_font
        ws9.cell(row=i, column=1).border = border
        ws9.cell(row=i, column=1).alignment = left
        row_total = 0
        for j, desa in enumerate(desa_list, start=2):
            cnt = int(((df["Kategori SKDR"].str.contains(re.escape(cat), regex=True)) &
                       (df["Desa/Kelurahan"] == desa)).sum())
            row_total += cnt
            c = ws9.cell(row=i, column=j, value=cnt)
            c.font, c.border, c.alignment = normal_font, border, center
        c = ws9.cell(row=i, column=tot_col, value=row_total)
        c.font, c.border, c.alignment = bold_font, border, center
    ws9.column_dimensions["A"].width = 38
    for j in range(2, tot_col + 1):
        ws9.column_dimensions[get_column_letter(j)].width = 11
    ws9.freeze_panes = "B2"
    if not active_cats:
        ws9.cell(row=2, column=1,
                 value="Tidak ada kasus yang termasuk kategori SKDR pada data ini.").font = normal_font

    wb.save(out_path)


# ------------------------------------------------------------------
# 4. PROGRAM UTAMA
# ------------------------------------------------------------------
def main():
    if len(sys.argv) > 1:
        src_path = sys.argv[1]
    else:
        candidates = [f for f in glob.glob("*.xlsx") if "Klasifikasi" not in f]
        if not candidates:
            print("ERROR: Tidak ada file .xlsx ditemukan di folder ini.")
            print('Cara pakai: python3 klasifikasi_icd10_v3.py "nama_file_rekap.xlsx"')
            sys.exit(1)
        src_path = candidates[0]
        print(f"(Tidak ada nama file disebutkan, memakai: {src_path})")

    if not os.path.exists(src_path):
        print(f"ERROR: File '{src_path}' tidak ditemukan.")
        sys.exit(1)

    print(f"Membaca & memproses: {src_path} ...")
    df = parse_workbook(src_path)
    if df.empty:
        print("ERROR: Tidak ada data kunjungan yang berhasil dibaca dari file ini.")
        sys.exit(1)

    base = os.path.splitext(os.path.basename(src_path))[0]
    out_path = f"{base}_Klasifikasi_SKDR.xlsx"
    build_output(df, out_path)

    print(f"Selesai! {len(df)} kunjungan berhasil diproses.")
    print(f"File hasil disimpan sebagai: {out_path}")


if __name__ == "__main__":
    main()
