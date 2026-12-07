#!/usr/bin/env python3
"""
=============================================================
BKU OTOMASI V4
- Menulis NILAI MURNI (bukan rumus) ke Input BKU, BELANJA,
  REKAP, dan REALISASI RPD.
- Meniru persis logika SUMIFS pada TEMPLATE_MASTER_BKU.xlsx.
Copyright: johnbintang69
=============================================================
"""
import openpyxl, os, shutil, calendar
from datetime import datetime
from collections import defaultdict
from openpyxl.utils import column_index_from_string

TEMPLATE_PATH = r"E:\BKU_Otomasi_2027\TEMPLATE_MASTER_BKU.xlsx"
INPUT_PATH    = r"E:\BKU_Otomasi_2027\transaksi_input.xlsx"
OUTPUT_DIR    = r"E:\BKU_Otomasi_2027"
OUTPUT_PATH   = os.path.join(
    OUTPUT_DIR, f"BKU_TK_ABA_02_Otomatis_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")

DATA_START_ROW = 10
DATA_END_ROW   = 95

# 5.1.02.01.01.0055 (Air Mineral Galon) belum ada di daftar BELANJA -> 0053 (Makanan & Minuman Jamuan Tamu)
KODE_MAP = {"5.1.02.01.01.0055": "5.1.02.01.01.0053"}
KODE_INT = {"100602"}          # wajib integer


def parse_tanggal(val):
    if val is None:
        return None
    if isinstance(val, datetime):
        return val
    s = str(val).strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    try:
        d, m, y = map(int, s.split('/'))
        d = min(d, calendar.monthrange(y, m)[1])
        return datetime(y, m, d)
    except Exception:
        return None


def load_transactions():
    wb = openpyxl.load_workbook(INPUT_PATH, data_only=True)
    ws = wb.active
    txns = []
    for r in range(2, ws.max_row + 1):
        uraian = ws.cell(r, 2).value
        if not uraian:
            continue
        tanggal = parse_tanggal(ws.cell(r, 1).value)
        masuk = float(ws.cell(r, 3).value or 0)
        keluar = float(ws.cell(r, 4).value or 0)
        kategori = str(ws.cell(r, 5).value or "Kas").strip()
        no_bukti = ws.cell(r, 6).value
        ntpn = ws.cell(r, 7).value
        kode_kegiatan = str(ws.cell(r, 8).value).strip() if ws.cell(r, 8).value else None
        kode = ws.cell(r, 9).value
        kode = str(kode).strip() if kode is not None else None

        # Normalisasi kode
        if kode in KODE_MAP:
            kode = KODE_MAP[kode]
        if kode in KODE_INT:
            kode = int(kode)

        txns.append(dict(tanggal=tanggal, uraian=uraian, masuk=masuk, keluar=keluar,
                         kategori=kategori, no_bukti=no_bukti, ntpn=ntpn,
                         kode_kegiatan=kode_kegiatan, kode_rekening=kode))
    print(f"Loaded {len(txns)} transaksi dari {INPUT_PATH}")
    return txns


def code_key(x):
    """Normalisasi kode jadi string tanpa .0 untuk perbandingan."""
    if x is None:
        return ""
    if isinstance(x, float) and x.is_integer():
        return str(int(x))
    return str(x).strip()


def build_filters(txns):
    """SUMIFS versi Python: filter berdasarkan kode rekening (+kategori opsional)."""
    def s_h(kode, kategori=None):
        kode = code_key(kode)
        return sum(t["masuk"] for t in txns
                   if code_key(t["kode_rekening"]) == kode
                   and (kategori is None or t["kategori"].upper() == kategori.upper()))

    def s_i(kode, kategori=None):
        kode = code_key(kode)
        return sum(t["keluar"] for t in txns
                   if code_key(t["kode_rekening"]) == kode
                   and (kategori is None or t["kategori"].upper() == kategori.upper()))

    return s_h, s_i


# ------------------------------------------------------------------
# 1. INPUT BKU
# ------------------------------------------------------------------
def write_input_bku(wb, txns):
    ws = wb["Input BKU"]
    ws.protection.sheet = False
    ws["D3"].value  # nama sekolah (tidak diubah)

    saldo = 0.0
    n = 0
    for t in txns:
        if n >= (DATA_END_ROW - DATA_START_ROW + 1):
            print("[WARN] baris melebihi kapasitas template, dipotong.")
            break
        r = DATA_START_ROW + n
        n += 1

        ws.cell(r, 1, n)                    # A  NO
        c = ws.cell(r, 2, t["tanggal"])     # B  TANGGAL
        c.number_format = "DD-MM-YYYY"
        ws.cell(r, 4, t["kode_kegiatan"])   # D  KODE KEGIATAN
        ws.cell(r, 5, t["kode_rekening"])   # E  KODE REKENING
        ws.cell(r, 6, t["no_bukti"])        # F  NO. BUKTI
        ws.cell(r, 7, t["uraian"])          # G  URAIAN
        ws.cell(r, 8, t["masuk"])           # H  PENERIMAAN
        ws.cell(r, 9, t["keluar"])          # I  PENGELUARAN
        saldo += t["masuk"] - t["keluar"]
        ws.cell(r, 10, round(saldo, 2))     # J  SALDO
        ws.cell(r, 11, t["kategori"])       # K  KATEGORI
        ws.cell(r, 12, t["ntpn"])           # L  NTPN

    last = DATA_START_ROW + n - 1

    # Bersihkan sisa baris bila ada data lama
    for r in range(last + 1, DATA_END_ROW + 1):
        for col in range(1, 13):
            ws.cell(r, col).value = None

    tot_h = round(sum(t["masuk"] for t in txns), 2)
    tot_i = round(sum(t["keluar"] for t in txns), 2)
    ws["H96"] = tot_h
    ws["I96"] = tot_i
    ws["J96"] = round(tot_h - tot_i, 2)
    ws["E100"] = ws["J96"].value
    ws["E102"] = None   # diisi setelah REKAP dihitung
    ws["E103"] = None
    ws["E104"] = None
    print(f"Input BKU: {n} baris | Penerimaan {tot_h:,.0f} | Pengeluaran {tot_i:,.0f}")
    return tot_h, tot_i


# ------------------------------------------------------------------
# 2. BELANJA
# ------------------------------------------------------------------
BELANJA_RANGES = {4: (5, 25), 26: (27, 83), 86: (87, 108), 110: (111, 120)}


def write_belanja(wb, txns):
    ws = wb["BELANJA"]
    ws.protection.sheet = False

    agg = defaultdict(lambda: {"total": 0.0, "kas": 0.0, "bank": 0.0})
    for t in txns:
        k = code_key(t["kode_rekening"])
        # Hanya kode belanja 5.1... / 5.2... (bukan 5000/5007/5058 dst)
        if not (k.startswith("5.1") or k.startswith("5.2")):
            continue
        agg[k]["total"] += t["keluar"]
        if t["kategori"].upper() == "KAS":
            agg[k]["kas"] += t["keluar"]
        else:
            agg[k]["bank"] += t["keluar"]

    code_to_row = {}
    for r in range(5, 121):
        cv = ws.cell(r, 1).value
        if cv is None:
            continue
        code_to_row[code_key(cv)] = r

    # Rincian
    missing = []
    for k, a in agg.items():
        if k in code_to_row:
            r = code_to_row[k]
            ws.cell(r, 3, round(a["total"], 2))
            ws.cell(r, 4, round(a["kas"], 2))
            ws.cell(r, 5, round(a["bank"], 2))
        else:
            missing.append((k, a["total"]))
    if missing:
        print("[WARNING] Kode belanja tidak terdaftar di sheet BELANJA:")
        for k, v in sorted(missing):
            print(f"   - {k}  Rp {v:,.0f}")

    # Nol-kan baris rincian yang tidak terpakai
    for r in range(5, 121):
        if ws.cell(r, 1).value is None:
            continue
        if not isinstance(ws.cell(r, 3).value, (int, float)):
            ws.cell(r, 3, 0.0)
        if not isinstance(ws.cell(r, 4).value, (int, float)):
            ws.cell(r, 4, 0.0)
        if not isinstance(ws.cell(r, 5).value, (int, float)):
            ws.cell(r, 5, 0.0)

    # Subtotal per kelompok (C, D, E)
    for target, (a, b) in BELANJA_RANGES.items():
        for col in (3, 4, 5):
            s = sum(ws.cell(r, col).value for r in range(a, b + 1)
                    if isinstance(ws.cell(r, col).value, (int, float)))
            ws.cell(target, col, round(s, 2))
        for col in (6, 7, 8, 9):   # F,G,H,I -> tarik/setor tunai, isi sesuai kode
            pass

    # F4 = H(100601 Kas), G4 = H(100602 Kas), H4 = I(100601 Kas), I4 = I(100602 Kas)
    s_h, s_i = build_filters(txns)
    ws["F4"] = s_h("100601", "Kas")
    ws["G4"] = s_h("100602", "Kas")
    ws["H4"] = s_i("100601", "Kas")
    ws["I4"] = s_i("100602", "Kas")
    for col in (6, 7, 8, 9):
        ws.cell(26, col, 0.0)

    for col in (6, 7, 8, 9):
        ws.cell(86, col, 0.0)
        ws.cell(110, col, 0.0)

    # Group total: r3 = r4 + r26 ; r1 = r3 + r86 + r110
    for col in (3, 4, 5):
        ws.cell(3, col, round(ws.cell(4, col).value + ws.cell(26, col).value, 2))
        ws.cell(1, col, round(ws.cell(3, col).value + ws.cell(86, col).value
                              + ws.cell(110, col).value, 2))
    for col in (6, 7, 8, 9):
        ws.cell(3, col, round((ws.cell(4, col).value or 0) + (ws.cell(26, col).value or 0), 2))
        ws.cell(1, col, round((ws.cell(3, col).value or 0) + (ws.cell(86, col).value or 0)
                              + (ws.cell(110, col).value or 0), 2))

    # Kolom K..O (STANDAR, INDIKATOR, URAIAN KEGIATAN, REALISASI, KODE PAJAK)
    for r in range(3, 121):
        src = r + 7                      # BELANJA r  <-> Input BKU r+7
        kode_kg = wb["Input BKU"].cell(src, 4).value
        kode_rk = wb["Input BKU"].cell(src, 5).value
        realisasi = wb["Input BKU"].cell(src, 9).value

        if kode_kg:
            kk = str(kode_kg).strip()
            ws.cell(r, 11, kk[:2])
            try:
                ws.cell(r, 12, int(kk[3:5]))
            except ValueError:
                ws.cell(r, 12, None)
            ws.cell(r, 13, kk[6:8] if len(kk) >= 8 else None)
        else:
            ws.cell(r, 11, None); ws.cell(r, 12, None); ws.cell(r, 13, None)

        ws.cell(r, 14, realisasi if realisasi else 0.0)

        if kode_rk is not None:
            kr = code_key(kode_rk)
            try:
                ws.cell(r, 15, int(kr[0]))
            except (ValueError, IndexError):
                ws.cell(r, 15, None)
        else:
            ws.cell(r, 15, None)

    print(f"BELANJA: Total C1 = {ws['C1'].value:,.0f} | Kas D1 = {ws['D1'].value:,.0f} "
          f"| Bank E1 = {ws['E1'].value:,.0f}")
    return ws


# ------------------------------------------------------------------
# 3. REKAP
# ------------------------------------------------------------------
def write_rekap(wb, txns):
    ws = wb["REKAP"]
    ws.protection.sheet = False
    ws_in = wb["Input BKU"]
    bel = wb["BELANJA"]
    s_h, s_i = build_filters(txns)

    ws["B6"] = ws_in["D3"].value or ""
    ws["C6"] = str(ws_in["D2"].value or "")
    ws["D6"] = ws_in["D5"].value or ""

    E6 = s_h("6110701", "Kas")          # Saldo Tunai
    F6 = s_h("6110702", "Bank")         # Saldo Bank
    G6 = s_h("6110703", "Bank")         # Saldo Bunga
    H6 = s_h("505801", "Bank")          # Admin Bank
    I6 = s_h("505802", "Bank")          # Kelebihan pengembalian admin

    J6 = s_h("4.3.1.01.02.01", "Bank")  # Transfer Tahap I
    K6 = s_h("4.3.1.01.02.02", "Bank")  # Transfer Tahap II
    L6 = J6 + K6

    M6 = ((s_h("100602", "Kas") + s_h("100601", "Kas"))
          - (s_i("100602", "Kas") + s_i("100601", "Kas")))

    N6 = float(bel["C4"].value or 0)
    O6 = float(bel["C26"].value or 0)
    P6 = float(bel["C86"].value or 0)
    Q6 = float(bel["C110"].value or 0)
    R6 = N6 + O6 + P6 + Q6

    # Pajak
    S6 = s_h("411121100") + s_h("411121402")
    T6 = s_i("411121100") + s_i("411121402")
    U6 = S6 - T6
    V6 = s_h("411124104") + s_h("411124100")
    W6 = s_i("411124104") + s_i("411124100")
    X6 = V6 - W6
    Y6 = s_h("411211100") + s_h("411211920")
    Z6 = s_i("411211100") + s_i("411211920")
    AA6 = Y6 - Z6
    AB6 = s_h("404054110208")
    AC6 = s_i("404054110208")
    AD6 = AB6 - AC6
    AE6 = S6 + V6 + Y6 + AB6
    AF6 = T6 + W6 + Z6 + AC6
    AG6 = AE6 - AF6

    D3  = float(bel["D3"].value or 0)
    D86 = float(bel["D86"].value or 0)
    D110 = float(bel["D110"].value or 0)
    E3  = float(bel["E3"].value or 0)
    E86 = float(bel["E86"].value or 0)
    E110 = float(bel["E110"].value or 0)

    AH6 = E6 + M6 - D3 - D86 - D110          # Kas Tunai
    AI6 = (F6 + L6 - M6) - E3 - E86 - E110   # Kas Bank
    AJ6 = AH6 + AI6

    AK6 = s_h("1051", "Bank")
    AL6 = s_i("5007", "Bank")
    AM6 = AK6 - AL6
    AN6 = s_i("5058", "Bank")
    AO6 = s_h("5008", "Bank")
    AP6 = AN6 - AO6
    AQ6 = s_h("1000", "Bank")
    AR6 = s_i("1000", "Bank")
    AS6 = s_i("5009", "Bank")

    AT6 = AI6 + AM6 - AP6 + AQ6 - AR6 - AS6
    AU6 = AT6 + AH6 + AG6
    AV6 = "Uang tunai melebihi ketentuan (maksimal 5 juta)" if AH6 > 5_000_000 else ""

    values = dict(E6=E6, F6=F6, G6=G6, H6=H6, I6=I6,
                  J6=J6, K6=K6, L6=L6, M6=M6,
                  N6=N6, O6=O6, P6=P6, Q6=Q6, R6=R6,
                  S6=S6, T6=T6, U6=U6, V6=V6, W6=W6, X6=X6,
                  Y6=Y6, Z6=Z6, AA6=AA6, AB6=AB6, AC6=AC6, AD6=AD6,
                  AE6=AE6, AF6=AF6, AG6=AG6,
                  AH6=AH6, AI6=AI6, AJ6=AJ6,
                  AK6=AK6, AL6=AL6, AM6=AM6, AN6=AN6, AO6=AO6, AP6=AP6,
                  AQ6=AQ6, AR6=AR6, AS6=AS6,
                  AT6=AT6, AU6=AU6)
    for cell, v in values.items():
        ws[cell] = round(v, 2) if isinstance(v, float) else v
    ws["AV6"] = AV6

    # Saldo di bawah Input BKU
    wb["Input BKU"]["E102"] = round(AT6, 2)
    wb["Input BKU"]["E103"] = round(AH6, 2)
    wb["Input BKU"]["E104"] = round(AT6 + AH6, 2)

    print(f"REKAP: R6 (Realisasi Belanja) = {R6:,.0f} | Kas Tunai = {AH6:,.0f} "
          f"| Kas Bank = {AI6:,.0f} | BKU = {AU6:,.0f}")
    return AH6, AI6, AT6, AU6, R6


# ------------------------------------------------------------------
# 4. REALISASI RPD
# ------------------------------------------------------------------
COL_INDIKATOR = {"C": 1, "D": 2, "E": 3, "F": 4, "G": 5, "H": 6, "I": 7,
                 "J": 8, "K": 9, "L": 12, "M": 13, "N": 14, "O": 15, "P": 16, "Q": 20}


def write_realisasi_rpd(wb, txns):
    ws = wb["REALISASI RPD"]
    ws.protection.sheet = False

    matrix = defaultdict(float)   # (standar "01", indikator int) -> nilai
    for t in txns:
        if not t["kode_kegiatan"] or t["keluar"] <= 0:
            continue
        kr = code_key(t["kode_rekening"])
        if not kr.startswith("5"):
            continue
        kk = t["kode_kegiatan"]
        if len(kk) < 5:
            continue
        try:
            ind = int(kk[3:5])
        except ValueError:
            continue
        matrix[(kk[:2], ind)] += t["keluar"]

    for row, standar in enumerate([f"{i:02d}" for i in range(1, 9)], start=6):
        for col_letter, ind in COL_INDIKATOR.items():
            col = column_index_from_string(col_letter)
            ws.cell(row, col, round(matrix.get((standar, ind), 0.0), 2))

        total_row = sum(ws.cell(row, column_index_from_string(cl)).value or 0
                        for cl in COL_INDIKATOR)
        ws.cell(row, 18, round(total_row, 2))   # R

    for col_letter in COL_INDIKATOR:
        col = column_index_from_string(col_letter)
        total_col = sum(ws.cell(r, col).value or 0 for r in range(6, 14))
        ws.cell(14, col, round(total_col, 2))

    grand = sum(ws.cell(r, 18).value or 0 for r in range(6, 14))
    ws.cell(14, 18, round(grand, 2))
    print(f"REALISASI RPD: grand total R14 = {grand:,.0f}")
    return grand


# ------------------------------------------------------------------
def main():
    print("=" * 62)
    print(" BKU OTOMASI V4 - nilai murni, tanpa rumus")
    print(" Copyright: johnbintang69")
    print("=" * 62)

    if os.path.exists(OUTPUT_PATH):
        os.remove(OUTPUT_PATH)
    shutil.copy2(TEMPLATE_PATH, OUTPUT_PATH)

    txns = load_transactions()
    wb = openpyxl.load_workbook(OUTPUT_PATH)

    for name in wb.sheetnames:
        wb[name].protection.sheet = False
    print("Proteksi sheet dimatikan untuk semua sheet.")

    write_input_bku(wb, txns)
    write_belanja(wb, txns)
    write_rekap(wb, txns)
    write_realisasi_rpd(wb, txns)

    wb.save(OUTPUT_PATH)
    print(f"\nTersimpan: {OUTPUT_PATH}")

    # ---------- VERIFIKASI ----------
    print("\n--- VERIFIKASI (data_only=True) ---")
    wb2 = openpyxl.load_workbook(OUTPUT_PATH, data_only=True)
    rk = wb2["REKAP"]
    for cell in ["J6", "K6", "L6", "M6", "R6", "AH6", "AI6", "AT6", "AU6"]:
        v = rk[cell].value
        print(f"  REKAP!{cell:<4} = {v!r}  ({type(v).__name__})")
    rpd = wb2["REALISASI RPD"]
    print(f"  REALISASI RPD!R14 = {rpd['R14'].value!r}  ({type(rpd['R14'].value).__name__})")
    bl = wb2["BELANJA"]
    print(f"  BELANJA!C1 = {bl['C1'].value!r} | C3 = {bl['C3'].value!r} | C4 = {bl['C4'].value!r}")

    # Konsistensi
    r6 = rk["R6"].value or 0
    r14 = rpd["R14"].value or 0
    tot_belanja = bl["C1"].value or 0
    print("\n--- CEK KONSISTENSI ---")
    print(f"  BELANJA!C1      = {tot_belanja:,.0f}")
    print(f"  REKAP!R6        = {r6:,.0f}")
    print(f"  RPD!R14         = {r14:,.0f}")
    print("  Status:", "COCOK" if abs(tot_belanja - r6) < 1 and abs(r6 - r14) < 1 else "ADA SELISIH")


if __name__ == "__main__":
    main()