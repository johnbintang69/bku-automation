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
"E:\BKU_Otomasi_2027\JALANKAN_BKU.bat"

Atau langsung dengan Python:
"C:/Users/Acer/AppData/Local/Programs/Python/Python312/python.exe" bku_automation.py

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
PERBAIKAN LOGIKA & PIPELINE MURNI (DES 2026)
================================
- Pipeline Murni PDF ARKAS: Tidak ada lagi ketergantungan/salin data manual dari referensi. Seluruh data murni dari hasil parse PDF.
- INDEX/MATCH Dinamis: Kolom K dan L di sheet BELANJA sekarang menggunakan INDEX/MATCH untuk mencocokkan kode standar/indikator berdasarkan kode kegiatan di Input BKU, sehingga meskipun urutan baris transaksi dari PDF berbeda, baris REALISASI RPD tetap akurat dan total klop 8.999.000.
- SUMIF Wildcard: Formula di sheet BELANJA otomatis mendukung pencarian sub-rekening via wildcard `*`.

================================
ISI FOLDER PROYEK
================================
bku_automation.py     script utama pengisi BKU
parse_arkas.py        parser PDF ARKAS -> transaksi_tahap1/2.xlsx
JALANKAN_BKU.bat      launcher (klik dua kali)
kb_exact.json         kode untuk uraian yang persis sama
kb_exact_ref.json     basis referensi data akurat Jan-Jun
kb_keyword_rules.json kode untuk uraian berbasis kata kunci
rek_to_kategori.json  mapping kode rekening -> kategori Bank/Kas
transaksi_input.xlsx  data transaksi yang akan dimasukkan
sample\               PDF ARKAS per bulan
sample_bku_betul\     file BKU contoh yang benar (acuan)
