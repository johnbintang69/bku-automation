#!/usr/bin/env python3
"""
=============================================================
BKU OTOMASI - TK AISYIAH BUSTANUL ATHFAL 02
=============================================================
MODE: REPLACE (timpa dari atas)

Data di sheet 'Input BKU' dibersihkan mulai baris 10, lalu diisi
ulang PERSIS mengikuti urutan baris di transaksi_input.xlsx.
Tanggal tidak di-sort -- apa pun urutan di file input, itulah
urutan yang masuk ke BKU.

Kalau transaksi lebih banyak dari kapasitas template, blok
penutup (JUMLAH, tanda tangan, dll) digeser otomatis ke bawah.
=============================================================
Cara pakai:
  1. Isi transaksi_input.xlsx (sheet 'Transaksi')
  2. Klik JALANKAN_BKU.bat
  3. Buka file BKU_TK_ABA_02_Otomatis_*.xlsx
=============================================================
"""
import json, os, sys, re
from datetime import datetime, timedelta
from copy import copy
import openpyxl

# ===== KONFIGURASI =====
BASE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(BASE, "BKU TK ABA 02-tahap 2 juli-september 2026_4.xlsx")
KB_EXACT = os.path.join(BASE, "kb_exact.json")
KB_KEYWORDS = os.path.join(BASE, "kb_keyword_rules.json")
INPUT_XLSX = os.path.join(BASE, "transaksi_input.xlsx")
INPUT_JSON = os.path.join(BASE, "transaksi_input.json")
STAMP = f"{datetime.now():%Y%m%d_%H%M}"
OUTPUT = os.path.join(BASE, f"BKU_TK_ABA_02_Otomatis_{STAMP}.xlsx")

DATA_START_ROW = 10
COL = {"NO":1,"TGL":2,"KEG":4,"REK":5,"BUKTI":6,"URAIAN":7,
       "MASUK":8,"KELUAR":9,"SALDO":10,"KAT":11,"NTPN":12}
LAST_COL = 12

NAMA_BULAN = ["", "Januari","Februari","Maret","April","Mei","Juni","Juli",
              "Agustus","September","Oktober","November","Desember"]
NAMA_HARI = ["Senin","Selasa","Rabu","Kamis","Jumat","Sabtu","Minggu"]


# ================= UTILITAS =================
def parse_rupiah(s):
    """'9.000.000' / '9,000,000' / 9000000 -> 9000000"""
    if s is None or s == "":
        return 0
    if isinstance(s, (int, float)):
        return int(s)
    t = re.sub(r"[^\d\-]", "", str(s))
    return int(t) if t not in ("", "-") else 0


def parse_tanggal(s):
    """datetime / 'DD-MM-YYYY' / 'DD/MM/YYYY' / 'YYYY-MM-DD' -> datetime.

    Tanggal tidak valid (mis. 31/09/2026, September cuma 30 hari) otomatis
    dikoreksi ke hari terakhir bulan itu + peringatan, supaya transaksi tidak hilang.
    """
    if isinstance(s, datetime):
        return s
    t = str(s).strip()
    if not t:
        raise ValueError("Tanggal kosong")
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d.%m.%Y", "%d-%m-%y", "%d/%m/%y"):
        try:
            return datetime.strptime(t, fmt)
        except ValueError:
            continue

    # Gagal total -> coba parse manual D/M/Y lalu clamp ke hari terakhir bulan
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$", t)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            # hari terakhir bulan itu
            if mo == 12:
                last = datetime(y + 1, 1, 1)
            else:
                last = datetime(y, mo + 1, 1)
            last_day = (last - timedelta(days=1)).day
            fixed = datetime(y, mo, min(d, last_day))
            print(f"[!] Tanggal '{t}' tidak valid -> dikoreksi jadi "
                  f"{fixed:%d/%m/%Y} (bulan hanya punya {last_day} hari)")
            return fixed
        except ValueError:
            pass

    # Tanggal tidak dikenal sama sekali -> None (baris di-skip)
    return None


def norm_keg(k):
    """'06.05.10.' -> '06.05.10'"""
    return str(k).strip().rstrip(".") if k else ""


# ================= KODE KEGIATAN & REKENING =================
_kb_exact = _kb_kw = None
_rek_to_kat = None

def _load_kb():
    global _kb_exact, _kb_kw
    if _kb_exact is None:
        with open(KB_EXACT, encoding="utf-8") as f:
            _kb_exact = json.load(f)
    if _kb_kw is None:
        with open(KB_KEYWORDS, encoding="utf-8") as f:
            _kb_kw = json.load(f)

def _load_rek_to_kat():
    global _rek_to_kat
    if _rek_to_kat is None:
        mapping_path = os.path.join(BASE, "rek_to_kategori.json")
        if os.path.exists(mapping_path):
            with open(mapping_path, encoding="utf-8") as f:
                _rek_to_kat = json.load(f)
        else:
            _rek_to_kat = {}


def tentukan_kode(uraian):
    """-> (kode_kegiatan, kode_rekening, sumber)"""
    _load_kb()
    u = str(uraian).strip().lower()

    if u in _kb_exact:
        e = _kb_exact[u]
        return norm_keg(e.get("kode_kegiatan", "")), e.get("kode_rekening", ""), "exact"

    best = None
    for kata_kunci, keg, rek in _kb_kw:
        for kw in kata_kunci:
            if kw in u and (best is None or len(kw) > best[0]):
                best = (len(kw), norm_keg(keg), rek, kw)
    if best:
        return best[1], best[2], f"keyword:{best[3]}"

    return "", "", "KOSONG-PERIKSA-MANUAL"


# ================= STYLE =================
def salin_style(src, dst):
    if src.has_style:
        dst.font = copy(src.font)
        dst.alignment = copy(src.alignment)
        dst.border = copy(src.border)
        dst.fill = copy(src.fill)
        dst.number_format = src.number_format


# ================= BACA INPUT =================
def baca_transaksi():
    if os.path.exists(INPUT_XLSX):
        wb = openpyxl.load_workbook(INPUT_XLSX, data_only=True)
        ws = wb.active
        head = [str(c.value).strip().upper() if c.value else "" for c in ws[1]]
        idx = {h: i for i, h in enumerate(head)}
        txns = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not any(row):
                continue
            g = lambda k, d=None: row[idx[k]] if k in idx and idx[k] < len(row) else d
            uraian = str(g("URAIAN", "") or "").strip()
            if not uraian:
                continue
            txns.append({
                "tanggal": g("TANGGAL", ""),
                "uraian": uraian,
                "penerimaan": parse_rupiah(g("PENERIMAAN", 0)),
                "pengeluaran": parse_rupiah(g("PENGELUARAN", 0)),
                "kategori": str(g("KATEGORI", "Kas") or "Kas").strip(),
                "no_bukti": str(g("NO_BUKTI", "") or "").strip(),
                "ntpn": str(g("NTPN", "") or "").strip(),
                "kode_kegiatan": str(g("KODE_KEGIATAN", "") or "").strip(),
                "kode_rekening": str(g("KODE_REKENING", "") or "").strip(),
            })
        return txns, os.path.basename(INPUT_XLSX)

    if os.path.exists(INPUT_JSON):
        with open(INPUT_JSON, encoding="utf-8") as f:
            data = json.load(f)
        for t in data:
            t.setdefault("penerimaan", 0); t.setdefault("pengeluaran", 0)
            t.setdefault("kategori", "Kas"); t.setdefault("no_bukti", "")
            t.setdefault("ntpn", "")
        return data, os.path.basename(INPUT_JSON)

    return None, None


# ================= CARI BARIS JUMLAH =================
def cari_baris_jumlah(ws):
    """Label 'JUMLAH' ada di kolom D, bukan G."""
    for r in range(DATA_START_ROW, 1000):
        for c in range(1, LAST_COL + 1):
            v = ws.cell(r, c).value
            if v and str(v).strip().upper() == "JUMLAH":
                return r
    return None


def cari_akhir_blok(ws, start):
    """Baris terakhir yang masih terpakai (untuk tahu blok penutup sampai mana)."""
    end = start
    for r in range(start, start + 60):
        if any(ws.cell(r, c).value not in (None, "") for c in range(1, LAST_COL + 1)):
            end = r
    return end


# ================= GESER BLOK PENUTUP =================
def geser_blok(ws, start, n, end):
    """
    Geser isi baris [start..end] ke bawah sebanyak n baris.
    Dipakai kalau transaksi lebih banyak dari kapasitas template.
    Nilai + style disalin manual karena openpyxl tidak menerjemahkan
    referensi formula saat insert_rows.
    """
    snapshot = []
    for r in range(start, end + 1):
        cells = []
        for c in range(1, LAST_COL + 1):
            cell = ws.cell(r, c)
            cells.append((cell.value,
                          copy(cell.font), copy(cell.alignment),
                          copy(cell.border), copy(cell.fill),
                          cell.number_format))
        snapshot.append((r, cells, ws.row_dimensions[r].height))

    # bersihkan area lama
    for r in range(start, end + 1):
        for c in range(1, LAST_COL + 1):
            ws.cell(r, c).value = None

    # tulis ulang bergeser
    for r, cells, h in snapshot:
        nr = r + n
        for c, (v, f, a, b, fi, nf) in enumerate(cells, 1):
            cell = ws.cell(nr, c)
            cell.value = v
            cell.font = f
            cell.alignment = a
            cell.border = b
            cell.fill = fi
            cell.number_format = nf
        if h is not None:
            ws.row_dimensions[nr].height = h


# ================= MAIN =================
def main():
    print("=" * 66)
    print(" BKU OTOMASI - TK AISYIAH BUSTANUL ATHFAL 02  (mode: REPLACE)")
    print("=" * 66)

    txns, src_name = baca_transaksi()
    if txns is None:
        print("\n[ERROR] File input tidak ditemukan.")
        print("Isi dulu transaksi di 'transaksi_input.xlsx' (sheet 'Transaksi').")
        sys.exit(1)
    if not txns:
        print("\n[ERROR] File input kosong. Isi minimal 1 transaksi.")
        sys.exit(1)

    print(f"Input      : {src_name}  ->  {len(txns)} transaksi")

    wb = openpyxl.load_workbook(TEMPLATE, data_only=False)
    ws = wb["Input BKU"]

    # --- 1. Cari batas blok penutup di template ---
    sum_row = cari_baris_jumlah(ws)
    if sum_row is None:
        print("[ERROR] Baris 'JUMLAH' tidak ditemukan di template.")
        sys.exit(1)
    blok_akhir = cari_akhir_blok(ws, sum_row)
    kapasitas = sum_row - DATA_START_ROW
    print(f"Template   : baris JUMLAH = {sum_row}, kapasitas {kapasitas} baris")

    # --- 2. Buang baris tanggal tidak valid (mis. 31/09/2026) sebelum hitung kapasitas ---
    valid_txns = []
    for t in txns:
        if parse_tanggal(t.get("tanggal")) is None:
            print(f"[!] SKIP (tanggal tidak valid '{t.get('tanggal')}'): {t.get('uraian')}")
        else:
            valid_txns.append(t)
    txns = valid_txns

    # --- 2b. Kalau transaksi lebih banyak, geser blok penutup ---
    n = len(txns)
    if n > kapasitas:
        kurang = n - kapasitas
        print(f"Kapasitas kurang {kurang} baris -> menggeser blok penutup ke bawah")
        geser_blok(ws, sum_row, kurang, blok_akhir)
        sum_row += kurang
        blok_akhir += kurang

    # --- 3. Bersihkan data lama (baris 10 s/d sebelum JUMLAH) ---
    for r in range(DATA_START_ROW, sum_row):
        for c in range(1, LAST_COL + 1):
            ws.cell(r, c).value = None

    # --- 4. Tulis transaksi dari ATAS, urut sesuai file input ---
    style_src_row = DATA_START_ROW + 1       # baris data asli template (punya style)

    print(f"\n{'NO':>3}  {'TANGGAL':10}  {'URAIAN':40} {'PENGELUARAN':>12}  {'KEG':9} {'REKENING':21} SUMBER")
    print("-" * 132)

    r = DATA_START_ROW
    for i, t in enumerate(txns):
        tgl = parse_tanggal(t["tanggal"])
        if tgl is None:
            print(f"[!] SKIP: Tanggal tidak valid '{t['tanggal']}' di uraian '{t['uraian']}'")
            continue
        
        masuk = parse_rupiah(t["penerimaan"])
        keluar = parse_rupiah(t["pengeluaran"])

        # Kode kegiatan/rekening: pakai dari transaksi_input.xlsx kalau ada
        # (hasil parse PDF ARKAS yang akurat). Kalau kosong baru cari
        # lewat knowledge base berdasarkan uraian.
        keg = str(t.get("kode_kegiatan", "") or "").strip()
        rek = str(t.get("kode_rekening", "") or "").strip()
        if not keg and not rek:
            keg, rek, sumber = tentukan_kode(t["uraian"])
        else:
            sumber = "input"

        # NON-BELANJA: hanya isi Kode Rekening, Kode Kegiatan DIKOSONGKAN
        # (sesuai template asli: saldo, BOSP, bunga, pajak, tarik tunai, pergeseran)
        uraian_lower = t["uraian"].lower()
        is_non_belanja = any(k in uraian_lower for k in [
            "saldo bank", "saldo tunai", "saldo kas", "saldo buku",
            "dana bos", "bosp",
            "bunga bank", "bunga",
            "pajak bunga",
            "tarik tunai",
            "pergeseran"
        ])
        if is_non_belanja:
            keg = ""  # Kosongkan Kode Kegiatan untuk non-belanja

        ws.cell(r, COL["NO"], i + 1)
        ws.cell(r, COL["TGL"], tgl)
        ws.cell(r, COL["KEG"], keg)
        ws.cell(r, COL["REK"], rek)
        ws.cell(r, COL["BUKTI"], t.get("no_bukti", ""))
        ws.cell(r, COL["URAIAN"], t["uraian"])
        ws.cell(r, COL["MASUK"], masuk)
        ws.cell(r, COL["KELUAR"], keluar)

        # Saldo awal (baris 10-11)
        if r == DATA_START_ROW:
            ws.cell(r, COL["REK"], "6110702")  # Bank
            ws.cell(r, COL["SALDO"], f"=H{r}-I{r}")
        elif r == DATA_START_ROW + 1:
            ws.cell(r, COL["REK"], "6110701")  # Kas
            ws.cell(r, COL["SALDO"], f"=J{r-1}+H{r}-I{r}")
        else:
            ws.cell(r, COL["SALDO"], f"=J{r-1}+H{r}-I{r}")

        # Kategori diambil dari mapping rek_to_kategori berdasarkan kode rekening
        _load_rek_to_kat()
        kat = _rek_to_kat.get(str(rek).strip(), "Kas")

        # Paksa kategori saldo awal (baris 10-11)
        if r == DATA_START_ROW:
            kat = "Bank"
        elif r == DATA_START_ROW + 1:
            kat = "Kas"

        ws.cell(r, COL["KAT"], kat)
        if t.get("ntpn"):
            ws.cell(r, COL["NTPN"], t["ntpn"])

        for c in range(1, LAST_COL + 1):
            salin_style(ws.cell(style_src_row, c), ws.cell(r, c))
        ws.cell(r, COL["TGL"]).number_format = "dd/mm/yyyy;@"
        for c in (COL["MASUK"], COL["KELUAR"], COL["SALDO"]):
            ws.cell(r, c).number_format = "#,##0"

        print(f"{i+1:>3}  {tgl:%d-%m-%Y}  {t['uraian'][:40]:40} {keluar:>12,}  {keg:9} {rek:21} {sumber}")

    last_data_row = DATA_START_ROW + n - 1

    # --- 5. Update baris JUMLAH ---
    # Saldo awal (baris 10-11) TIDAK dihitung dalam JUMLAH, mulai dari baris 12 (transaksi pertama)
    FIRST_TRANSACTION_ROW = DATA_START_ROW + 2  # baris 12
    ws.cell(sum_row, COL["MASUK"], f"=SUM(H{FIRST_TRANSACTION_ROW}:H{last_data_row})")
    ws.cell(sum_row, COL["KELUAR"], f"=SUM(I{FIRST_TRANSACTION_ROW}:I{last_data_row})")
    ws.cell(sum_row, COL["SALDO"], f"=H{sum_row}-I{sum_row}")

    # --- 6. Update blok penutup (posisi label & rumus sesuai template asli) ---
    # Pristine template (Tahap 2): JUMLAH di R45, penutup:
    #   R48 'Pada hari ini ...'
    #   R49 'Saldo  Buku Kas Umum'  E = H{sum_row}
    #   R50 'Terdiri Dari :'
    #   R51 '- Saldo Bank'          E = I{sum_row}
    #   R52 '- Saldo Kas Tunai'     E = 0
    #   R53 'Jumlah'                E = E51+E52
    def _setlabel(offset, text, value=None, col=5):
        rr = sum_row + offset
        ws.cell(rr, 2, text)
        if value is not None:
            ws.cell(rr, col, value)

    _setlabel(3, "Pada hari ini, Buku Kas Umum ditutup dengan keadaan/posisi buku sebagai berikut :")
    _setlabel(4, "Saldo  Buku Kas Umum", f"=H{sum_row}")
    _setlabel(5, "Terdiri Dari :")
    _setlabel(6, "- Saldo Bank", f"=I{sum_row}")
    _setlabel(7, "- Saldo Kas Tunai", 0)
    _setlabel(8, "Jumlah", f"=E{sum_row+6}+E{sum_row+7}")

    tgl_akhir = parse_tanggal(txns[-1]["tanggal"])
    kalimat = (f"Pada hari ini {NAMA_HARI[tgl_akhir.weekday()]}, "
               f"{tgl_akhir.day} {NAMA_BULAN[tgl_akhir.month]} {tgl_akhir.year} "
               f"Buku Kas Umum ditutup dengan keadaan/posisi buku sebagai berikut :")
    for r in range(sum_row + 1, blok_akhir + 1):
        v = ws.cell(r, 2).value
        if isinstance(v, str) and v.startswith("Pada hari ini"):
            ws.cell(r, 2, kalimat)
            break

    # --- 8. Update label "Kec. xxx, dd Bulan yyyy" di blok tanda tangan ---
    for r in range(sum_row + 1, blok_akhir + 1):
        v = ws.cell(r, 2).value
        if isinstance(v, str) and v.strip().lower().startswith("kec."):
            kec = v.split(",")[0].strip()
            ws.cell(r, 2, f"{kec}, {tgl_akhir.day} {NAMA_BULAN[tgl_akhir.month]} {tgl_akhir.year}")
            break

    # --- 9. Baris kosong di antara data terakhir dan JUMLAH, pastikan bersih ---
    for r in range(last_data_row + 1, sum_row):
        for c in range(1, LAST_COL + 1):
            ws.cell(r, c).value = None

    # --- 10. Update helper columns di BELANJA (K=STANDAR, L=INDIKATOR, M=URAIAN, N=REALISASI, O=KODE PAJAK) ---
    # CATATAN PENTING:
    # Template asli memakai offset posisi kaku: K=LEFT('Input BKU'!D{R+7},2).
    # Itu hanya benar kalau urutan transaksi = urutan katalog rekening.
    # Karena transaksi masuk urut TANGGAL, offset itu meleset dan file referensi
    # harus ditambal manual di 17 sel. Di sini kita pakai INDEX/MATCH supaya
    # STANDAR/INDIKATOR diambil dari kode kegiatan milik rekening yang benar.
    belanja_ws = wb["BELANJA"]
    for bel_row in range(3, belanja_ws.max_row + 1):
        for c in range(11, 16):
            belanja_ws.cell(bel_row, c).value = None

    E_RANGE = "'Input BKU'!$E$11:$E$10051"
    D_RANGE = "'Input BKU'!$D$11:$D$10051"
    I_RANGE = "'Input BKU'!$I$11:$I$10051"

    for bel_row in range(3, belanja_ws.max_row + 1):
        kode = belanja_ws.cell(bel_row, 1).value
        if not kode:
            continue
        kode_str = str(kode).strip()
        # Hanya baris katalog rekening lengkap (5.1.02.01.01.xxxx) yang punya transaksi
        if len(kode_str) < 10:
            continue

        match = f"MATCH($A{bel_row},{E_RANGE},0)"
        keg = f"INDEX({D_RANGE},{match})"

        belanja_ws.cell(bel_row, 11, f'=IFERROR(LEFT({keg},2),"")')                 # K: STANDAR
        belanja_ws.cell(bel_row, 12, f'=IFERROR(MID({keg},4,2),"")')                # L: INDIKATOR
        belanja_ws.cell(bel_row, 13, f'=IFERROR(MID({keg},7,2),"")')                # M: URAIAN KEGIATAN
        belanja_ws.cell(bel_row, 14, f"=SUMIF({E_RANGE},$A{bel_row},{I_RANGE})")    # N: REALISASI
        belanja_ws.cell(bel_row, 15, f'=IFERROR(LEFT($A{bel_row},1),"")')           # O: KODE PAJAK

    # Bersihkan baris BELANJA di luar katalog (tidak dipakai)
    for bel_row in range(3, belanja_ws.max_row + 1):
        if not belanja_ws.cell(bel_row, 1).value:
            for c in range(11, 16):
                belanja_ws.cell(bel_row, c).value = None
    wb.save(OUTPUT)

    print("-" * 132)
    print(f"\nSELESAI -> {OUTPUT}")
    print(f"Baris terisi : {DATA_START_ROW} s/d {last_data_row}  ({n} transaksi)")
    print(f"JUMLAH       : baris {sum_row}")

    # Cek kode akhir: transaksi dengan kode kegiatan DAN rekening kosong
    manual = []
    for t in txns:
        keg = str(t.get("kode_kegiatan", "") or "").strip()
        rek = str(t.get("kode_rekening", "") or "").strip()
        if not keg and not rek:
            keg, rek, _ = tentukan_kode(t["uraian"])
        if not keg and not rek:
            manual.append(t["uraian"])
    if manual:
        print(f"\n[!] {len(manual)} transaksi kode kegiatan/rekeningnya masih KOSONG:")
        for u in manual:
            print(f"    - {u}")
        print("    Isi manual di Excel, atau tambahkan aturan di kb_keyword_rules.json")

    print("\nCatatan:")
    print(" - Sheet BELANJA / REKAP / REALISASI RPD otomatis terhitung saat dibuka di Excel.")
    print(" - Isi NTPN Pajak (kolom L) manual bila ada pajak yang dipungut.")


if __name__ == "__main__":
    main()