# Otomasi BKU TK ABA 02

Pipeline otomatis pengisi **Bookkeeper (BUKU)** dari data **PDF ARKAS** (rekening, transaksi, REALISASI RPD). Semua data murni dari export PDF ARKAS asli — tidak ada salin data referensi manual.

---

## Komponen & File

| File | Peran |
|---|---|
| `parse_arkas.py` | Parser PDF ARKAS → `transaksi_tahap1.xlsx` (Jan–Jun) & `transaksi_tahap2.xlsx` (Jul–Des) menggunakan `pdfplumber` + `kb_exact_ref.json` |
| `bku_automation.py` | Script utama mode **REPLACE**: membaca `transaksi_input.xlsx`, menulis ke sheet **BELANJA**, **REKAP**, **REALISASI RPD** |
| `JALANKAN_BKU.bat` | Launcher (CMD) |
| `transaksi_input.xlsx` | Data transaksi input (dihasilkan dari `parse_arkas.py`) |
| `transaksi_tahap1.xlsx` / `transaksi_tahap2.xlsx` | Hasil parse per tahap |
| `transaksi_tahap1.xlsx` / `transaksi_tahap2.xlsx` | Hasil parse PDF (79 baris Tahap 1, 70 baris Tahap 2) |
| `kb_exact_ref.json` | Kode transaksi terkurasi Jan–Jun 2026 (73 baris, basis referensi akurat) |
| `kb_keyword_rules.json` | Aturan kata kunci transaksi baru |
| `rek_to_kategori.json` | Mapping kode rekening → kategori **Bank** / **Kas** |
| `sample/` | PDF ARKAS per bulan (Jan–Jun Tahap 1, Jul–Des Tahap 2) |
| `sample_bku_betul/` | File BKU contoh acuan (Jan–Jun) |

---

## Prerequisites

- **Python 3.12.10** (interpreter: `C:/Users/Acer/AppData/Local/Programs/Python/Python312/python.exe`)
- **Venv Hermes** (pdfplumber): `C:/Users/Acer/AppData/Local/hermes/hermes-agent/venv/Scripts/python.exe`
- Pakai **`openpyxl`** dan **`pdfplumber`** (install via pip/wanget)
- PDF ARKAS di folder `sample/` atau download dari disk:
  - Disk: `C:\Users\Acer\Downloads\*.pdf`
  - Sample: `E:\BKU_Otomasi_2027\sample/`

> **Interpreter parse MUST be the one inside `hermes-agent/venv/Scripts/`** — pdfplumber terpasang di sana, bukan interpreter biasa.

---

## Tahap 1 (Jan – Jun) & Tahap 2 (Jul – Des)

1. **Pindahkan PDF ARKAS** ke `E:\BKU_Otomasi_2027\sample/`
   ```cmd
   copy "C:\Users\Acer\Downloads\*.pdf" "E:\BKU_Otomasi_2027\sample\" 
   ```
2. **Parse PDF jadi transaksi**:
   ```cmd
   "C:/Users/Acer/AppData/Local/hermes/hermes-agent/venv/Scripts/python.exe" parse_arkas.py
   ```
   Hasil: `transaksi_tahap1.xlsx` (Jan–Jun) & `transaksi_tahap2.xlsx` (Jul–Des).
3. **Rename hasil parse** ke `transaksi_input.xlsx`:
   - Tahap 1: `ren "E:\BKU_Otomasi_2027\transaksi_tahap1.xlsx" "transaksi_input.xlsx"`
   - Tahap 2: `ren "E:\BKU_Otomasi_2027\transaksi_tahap2.xlsx" "transaksi_input.xlsx"`
4. **Jalankan otomasi BKU**:
   ```cmd
   "E:\BKU_Otomasi_2027\JALANKAN_BKU.bat"
   ```
   Atau langsung dengan Python:
   ```cmd
   "C:/Users/Acer/AppData/Local/Programs/Python/Python312/python.exe" bku_automation.py
   ```
5. **Cek hasil** di folder proyek:
   - File: `BUKU_TK_ABA_02_Otomatis_YYYYMMDD_HHMM.xlsx`
   - Sheet **REKAP** & **REALISASI RPD** terisi otomatis.

---

## Hasil

- Sheet **REALISASI RPD** total = **8.999.000** (klop, sesuai referensi Jan–Jun).
- Semua kolom **BELANJA / REKAP / REALISASI RPD** dihitung ulang oleh Excel saat dibuka (`Ctrl+Alt+F9` jika belum muncul).
- Saldo awal Desember 2025 (kode **6110701 / 6110702 / 6110703**) sudah masuk di baris 10–11 Input BKU.

---

## Run

```cmd
cd /d "E:\BKU_Otomasi_2027"
python "C:/Users/Acer/AppData/Local/Programs/Python/Python312/python.exe" bku_automation.py
```

---

## Catatan Penting

- **Tidak ada kredensial** — jika ada, ganti `[REDACTED]`.
- Kode non-belanja otomatis: **5007** (Bunga Bank), **5008** (Pajak Bunga), **5058** (Admin Bank), **5000** (Tarik Tunai/Pergeseran), **100602** (Pergeseran Uang di Bank).
- Dana BOSP = kategori **"Bank"** (kode 5007), bukan "Kas".
- SUMIF BELANJA kolom N merujuk kode rekening di kolom E Input BKU (wildcard `*`).
- Upah Tukang di PDF pecah jadi 2 baris (100k + 100k); pipeline sudah menempelkan **fragment** di baris terdekat (1 baris 200.000).
- `copy_ref_to_input.py` dan `kb_exact_ref.json` (data referensi manual) **tidak digunakan** — pipeline murni dari PDF ARKAS.
