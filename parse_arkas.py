#!/usr/bin/env python3
"""
=============================================================
ARKAS PDF PARSER V4 - DINAMIS DAN BERSERANG
- Tahap 1: Januari - Juni 2026 (T1 = Terima Dana BOSP Tahap 1)
- Tahap 2: Juli - Desember 2026 (T2 = Terima Dana BOSP Tahap 2)
- Saldo Bank/Tunai tidak di-otomatisasi, user isi manual
=============================================================
"""
import os, re, json, sys
import openpyxl

try:
    import pdfplumber
except ImportError:
    print("Install dulu: python -m pip install pdfplumber")
    sys.exit(1)

BASE = os.path.dirname(os.path.abspath(__file__))
SAMPLE_DIR = os.path.join(BASE, "sample")
OUT_TAHAP1 = os.path.join(BASE, "transaksi_tahap1.xlsx")
OUT_TAHAP2 = os.path.join(BASE, "transaksi_tahap2.xlsx")

BULAN_MAP = {
    "januari": 1, "februari": 2, "maret": 3, "april": 4, "mei": 5, "juni": 6,
    "juli": 7, "agustus": 8, "september": 9, "oktober": 10, "november": 11, "desember": 12
}

# Mapping Transaksi Non-Belanja (Deterministik)
# Auto-mapping kode belanja 5.1.02.01.01.0055 -> 5.1.02.01.01.0053
# 100602 harus integer
KODE_MAP = {"5.1.02.01.01.0055": "5.1.02.01.01.0053"}
KODE_INT = {"100602"}

def get_kode_sandi(uraian):
    u = uraian.lower()
    # Saldo Bank/Tunai -- DIIJINKAN KOSONG, USER ISINI MANUAL
    if "saldo bank" in u or "saldo tunai" in u:
        return None, None, None  # No auto-fill!
    # Terima Dana BOSP
    if "terima dana bosp" in u or "transfer bop" in u:
        if "tahap 1" in u: return "4.3.1.01.02.01", "Bank", "Terima Dana BOSP T1"
        if "tahap 2" in u: return "4.3.1.01.02.02", "Bank", "Terima Dana BOSP T2"
    # Operasional Bank
    if "bunga bank" in u or "jasa giro" in u: return "1051", "Bank", "Bunga Bank"
    if "pajak bunga" in u or "autodebet" in u: return "5007", "Bank", "Pajak Bunga"
    if "tarik tunai" in u:   return "5000", "Bank", "Tarik Tunai"
    if "pergeseran uang" in u: return "100602", "Kas", "Pergeseran Uang"
    return None, None, None

def _to_int(s):
    if not s: return 0
    d = re.sub(r"[^\d]", "", str(s))
    return int(d) if d else 0

def parse_pdf(path, bulan_nama):
    tx_list = []
    saldo_bank_bulan_sebelumnya = 0
    
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            tbls = page.extract_tables()
            for tbl in tbls:
                for row in tbl:
                    if len(row) < 8: continue
                    tanggal = row[0]
                    keg = row[1]
                    rek = row[2]
                    bukti = row[3]
                    uraian = row[4]
                    masuk = row[5]
                    keluar = row[6]
                    saldo = row[7]
                    
                    if not uraian: continue
                    u = str(uraian).strip()
                    low_u = u.lower()
                    
                    # Skip header rows from PDF (repeated on each page)
                    if low_u in ["tanggal", "kode kegiatan", "kode rekening", "no. bukti", "uraian", "penerimaan", "pengeluaran", "saldo", "uraian", "5", "6", "7", "4", "3", "2", "1"]:
                        continue
                    # Skip page headers that appear between pages
                    if u in ["URAIAN", "5", "6", "7", "4", "3", "2", "1", "KODEREKENING", "KODEKEGIATAN"]:
                        continue
                    
                    # Deteksi Saldo Bank/Tunai - SIMPAN untuk next month
                    if "saldo bank bulan" in low_u:
                        saldo_bank_bulan_sebelumnya = _to_int(masuk) if masuk else 0
                        continue  # JANGAN EKSPOR ke file
                    if "saldo tunai bulan" in low_u:
                        continue  # JANGAN EKSPOR
                    
                    # Total Jumlah baris - ambil untuk verifikasi
                    if low_u == "jumlah":
                        continue
                    
                    # Parsing tanggal
                    tanggal_val = None
                    if isinstance(tanggal, str) and re.match(r"\d{1,2}[-/]\d{1,2}[-/]\d{2,4}", str(tanggal).strip()):
                        tanggal_val = tanggal
                    
                    # Kode & Kategori
                    s_rek, s_kat, s_lbl = get_kode_sandi(u)
                    
                    if s_rek:
                        tx_list.append({
                            "bulan": bulan_nama,
                            "tanggal": tanggal_val,
                            "uraian": u,
                            "penerimaan": _to_int(masuk),
                            "pengeluaran": _to_int(keluar),
                            "no_bukti": bukti,
                            "kode_kegiatan": "",
                            "kode_rekening": s_rek,
                            "kategori": s_kat,
                            "sumber": f"kode-sandi:{s_lbl}"
                        })
                    else:
                        # BELANJA (BPU) - ambil kode kegiatan & rekening
                        rek_clean = str(rek).replace("\n", "").strip() if rek else ""
                        # Gabungkan fragment bila ada (row[2] sering terbagi)
                        rek_final = rek_clean.rstrip(".")
                        
                        tx_list.append({
                            "bulan": bulan_nama,
                            "tanggal": tanggal_val,
                            "uraian": u,
                            "penerimaan": _to_int(masuk),
                            "pengeluaran": _to_int(keluar),
                            "no_bukti": bukti,
                            "kode_kegiatan": str(keg).replace("\n", "").strip() if keg else "",
                            "kode_rekening": rek_final,
                            "kategori": "Kas",  # Default belanja kas
                            "sumber": "pdf-arkas"
                        })
    
    return tx_list, saldo_bank_bulan_sebelumnya

def main():
    print("=" * 68)
    print(" ARKAS PDF PARSER V4 - Tahap 1 (Jan-Jun) & Tahap 2 (Juli-Dec)")
    print("=" * 68)
    
    pdfs = sorted(
        [f for f in os.listdir(SAMPLE_DIR) if f.lower().endswith(".pdf")],
        key=lambda x: BULAN_MAP.get(os.path.splitext(x)[0].lower(), 0)
    )
    print(f"Ditemukan {len(pdfs)} file PDF: {pdfs}")
    
    all_tx = []
    pdf_info = {}  # bulan -> {'penerimaan': X, 'pengeluaran': Y, 'saldo': Z}
    
    for f in pdfs:
        path = os.path.join(SAMPLE_DIR, f)
        bln_key = os.path.splitext(f)[0].lower()
        if bln_key not in BULAN_MAP: continue
        
        tx, _ = parse_pdf(path, bln_key.capitalize())
        all_tx.extend(tx)
        
        # Debug
        sum_in = sum(t['penerimaan'] for t in tx)
        sum_out = sum(t['pengeluaran'] for t in tx)
        pdf_info[bln_key.capitalize()] = {'masuk': sum_in, 'keluar': sum_out, 'count': len(tx)}
        print(f"  {f:15s} : {len(tx):3d} baris | Penerimaan: {sum_in:12,d} | Pengeluaran: {sum_out:12,d}")
    
    # Pisahkan Tahap 1 (Jan-Jun) dan Tahap 2 (Juli-Dec)
    t1 = [t for t in all_tx if BULAN_MAP[t['bulan'].lower()] <= 6]
    t2 = [t for t in all_tx if BULAN_MAP[t['bulan'].lower()] >= 7]
    
    print(f"\n=== SUMMARY ===")
    print(f"  Tahap 1 (Jan-Jun): {len(t1)} baris, total keluar: {sum(t['pengeluaran'] for t in t1):,}")
    print(f"  Tahap 2 (Juli-Dec): {len(t2)} baris, total keluar: {sum(t['pengeluaran'] for t in t2):,}")
    
    # Tambahkan Saldo Bank/Tunai Tahap 2 ke Tahap 2 (manual user akan mengisi Tahap 1)
    # User akan isi saldo awal bulan di Excel secara manual
    # Tambahan: Saldo Tunai Tahap 2 = Saldo Akhir Tahap 1 - Pengeluaran Tahap 1
    
    def save(txns, filename):
        if not txns:
            print(f"No transactions for {filename}")
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["TANGGAL", "URAIAN", "PENERIMAAN", "PENGELUARAN", "KATEGORI", "NO_BUKTI", "NTPN", "KODE_KEGIATAN", "KODE_REKENING", "SUMBER"])
        for t in txns:
            u = re.sub(r"\s*\([0-9]{10,}\)", "", t['uraian']).strip()
            # Normalisasi kode rekening
            kode = t['kode_rekening']
            if kode in KODE_MAP:
                kode = KODE_MAP[kode]
            if kode in KODE_INT:
                kode = int(kode)
            ws.append([
                t['tanggal'], u, t['penerimaan'], t['pengeluaran'],
                t['kategori'], t['no_bukti'], "",
                t['kode_kegiatan'], kode, t['sumber']
            ])
        wb.save(filename)
        print(f"Berhasil simpan {filename} ({len(txns)} baris)")
    
    save(t1, OUT_TAHAP1)
    save(t2, OUT_TAHAP2)
    
    # Copy ke transaksi_input.xlsx (default Tahap 1)
    import shutil
    shutil.copy(OUT_TAHAP1, os.path.join(BASE, "transaksi_input.xlsx"))
    print("transaksi_tahap1.xlsx disalin ke transaksi_input.xlsx")

if __name__ == "__main__":
    main()