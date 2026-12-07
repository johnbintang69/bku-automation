PANDUAN OTOMASI BKU TK ABA 02
================================
CARA MENJALANKAN (copy-paste di CMD)
================================

Buka CMD, lalu masuk ke folder proyek:
cd /d "E:\BKU_Otomasi_2027"

--- LANGKAH 1: Pindahkan PDF ARKAS ke folder sample ---
copy "C:\Users\Acer\Downloads\*.pdf" "E:\BKU_Otomasi_2027\sample\"

--- LANGKAH 2: Parse PDF jadi transaksi ---
"C:/Users/Acer/AppData/Local/hermes/hermes-agent/venv/Scripts/python.exe" parse_arkas.py

Hasil: transaksi_tahap1.xlsx (Jan-Jun) dan transaksi_tahap2.xlsx (Jul-Des)

--- LANGKAH 3: Rename hasil parse jadi input ---
Untuk Tahap 1 (Jan-Jun):
ren "E:\BKU_Otomasi_2027\transaksi_tahap1.xlsx" "transaksi_input.xlsx"

Untuk Tahap 2 (Jul-Des):
ren "E:\BKU_Otomasi_2027\transaksi_tahap2.xlsx" "transaksi_input.xlsx"

--- LANGKAH 4: Jalankan otomasi BKU ---
"C:/Users/Acer/AppData/Local/Programs/Python/Python312/python.exe" bku_automation_v2.py

Atau langsung klik: JALANKAN_BKU.bat (sudah diupdate untuk v2)

--- LANGKAH 5: Cek hasil ---
File hasil tersimpan di E:\BKU_Otomasi_2027\
Nama file: BKU_TK_ABA_02_Otomatis_YYYYMMDD_HHMM.xlsx
Sheet REKAP dan REALISASI RPD otomatis terisi.

Catatan: sheet BELANJA / REKAP / REALISASI RPD dihitung ulang oleh Excel saat
file dibuka. Kalau nilai belum muncul, tekan Ctrl+Alt+F9 di Excel.

================================
CATATAN PENTING
================================
- Jalankan semua command di dalam folder E:\BKU_Otomasi_2027
  (kalau CMD masih di drive lain, pakai "cd /d", bukan "cd")
- Setiap ganti tahap, rename ulang file hasil parse ke transaksi_input.xlsx
- Interpreter untuk parse_arkas.py WAJIB python dari folder hermes-agent/venv
  (karena pdfplumber terpasang di sana), bukan "python" biasa.
- Jika ada transaksi dengan kode KOSONG / tidak dikenal, tambahkan aturan
  keyword baru di kb_keyword_rules.json, lalu jalankan ulang LANGKAH 4.
- Kategori Bank/Kas per kode rekening diatur otomatis lewat rek_to_kategori.json
  (dibuat dari file contoh BKU yang benar), bukan diketik manual per transaksi.
- Saldo awal wajib ada di baris 10-11 Input BKU:
  baris 10 = Saldo Bank (rekening 6110702, kategori Bank)
  baris 11 = Saldo Tunai (rekening 6110701, kategori Kas)
- Selisih JUMLAH: pastikan kolom Pengeluaran (I) berisi ANGKA, bukan teks.
  Kalau ada sel yang tersimpan sebagai teks (mis. '700.000'), SUM() akan
  mengabaikannya dan total jadi kurang.
- Kolom NTPN (pajak) di Input BKU diisi manual bila ada pajak dipungut.
- File contoh/acuan BKU yang benar ada di folder:
  E:\BKU_Otomasi_2027\sample_bku_betul\

================================
ARsitektur TEMPLATE-BASED (DES 2026 - v2)
================================
- Menggunakan "BKU TK ABA 02-tahap 2 2026-2.xlsx" sebagai **master template**.
- Template sudah memiliki formula utuh di sheet: INDIKATOR, Kode Kegiatan ARKAS,
  Kode Rekening, Kode Bank-Pajak, BELANJA, REKAP, REALISASI RPD.
- Script hanya mengisi sheet **Input BKU** dari transaksi_input.xlsx.
- Seluruh rumus SUMIFS/INDEX/MATCH sudah benar di template → tidak perlu generate rumus.
- Output REKAP total "Sisa Kegiatan" = 0, REALISASI RPD = 9.001.000 (Tahap 2) setelah Ctrl+Alt+F9.

================================
ISI FOLDER PROYEK
================================
bku_automation_v2.py   script utama (template-based)
parse_arkas.py         parser PDF ARKAS -> transaksi_tahap1/2.xlsx
JALANKAN_BKU.bat       launcher (klik dua kali, memanggil v2)
kb_exact.json          kode untuk uraian yang persis sama
kb_exact_ref.json      basis referensi data akurat Jan-Jun
kb_keyword_rules.json  kode untuk uraian berbasis kata kunci
rek_to_kategori.json   mapping kode rekening -> kategori Bank/Kas
transaksi_input.xlsx   data transaksi yang akan dimasukkan
sample\                PDF ARKAS per bulan
sample_bku_betul\      file BKU contoh yang benar (acuan)
template\              master template BKU (2026-2.xlsx)

================================
COPYRIGHT
================================
Copyright: johnbintang69