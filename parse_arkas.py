#!/usr/bin/env python3
"""
=============================================================
ARKAS PDF PARSER -> TRANSAKSI BKU (Tahap 1 / Tahap 2)
=============================================================
Membaca semua PDF hasil export ARKAS dari folder sample/,
lalu menghasilkan dua file:
  - transaksi_tahap1.xlsx  (Januari - Juni)
  - transaksi_tahap2.xlsx  (Juli - Desember)

Yang ditangani otomatis:
  1. Kode rekening ARKAS yang terpotong 2 baris di PDF (di-join)
  2. Baris SALDO AWAL (Bank / Tunai) tetap dimasukkan dengan kode
     6110702 / 6110701 karena dipakai rumus REKAP
  3. Baris Bunga Bank (5007), Pajak Bunga (5008), Admin Bank (5058),
     Tarik Tunai & Pergeseran Uang (5000) diberi kode sandi bank
  4. Saldo awal bulan ke-2 dan seterusnya dibuang (biar tidak dobel),
     karena BKU hanya butuh saldo awal sekali di awal tahap
  5. Kategori Bank/Kas mengikuti pola template BKU

Cara pakai:
  python parse_arkas.py
=============================================================
"""
import os, re, json, sys
import openpyxl

try:
    import pdfplumber
except ImportError:
    print("Install dulu: python -m pip install pdfplumber")
    sys.exit(1)

# ===== PATH =====
BASE = os.path.dirname(os.path.abspath(__file__))
SAMPLE_DIR = os.path.join(BASE, "sample")
KB_EXACT = os.path.join(BASE, "kb_exact_ref.json")
KB_KEYWORDS = os.path.join(BASE, "kb_keyword_rules.json")
KODE_BELANJA = os.path.join(BASE, "Kode Belanja 2027.xlsx")
OUT_TAHAP1 = os.path.join(BASE, "transaksi_tahap1.xlsx")
OUT_TAHAP2 = os.path.join(BASE, "transaksi_tahap2.xlsx")

NAMA_BULAN = ["", "Januari","Februari","Maret","April","Mei","Juni",
              "Juli","Agustus","September","Oktober","November","Desember"]
BULAN_MAP = {b.lower(): i for i, b in enumerate(NAMA_BULAN) if b}

# ===== KODE SANDI WAJIB (dari sheet 'Kode Bank-Pajak' template) =====
# Urutan penting: yang paling spesifik lebih dulu.
KODE_SANDI = [
    # (kata kunci uraian, kode kegiatan, kode rekening, kategori)
    ("saldo bank bulan",        "", "6110702", "Bank"),
    ("saldo tunai bulan",       "", "6110701", "Kas"),
    ("saldo bank",              "", "6110702", "Bank"),
    ("saldo tunai",             "", "6110701", "Kas"),
    # Bunga Bank & Pajak Bunga DIHAPUS dari KODE_SANDI supaya kb_exact yang menangani (dengan nilai benar per bulan)
    ("pembayaran bunga",        "", "1051",    "Bank"),
    ("autodebet bunga",         "", "5007",    "Bank"),
    ("pengembalian admin",      "", "5008",    "Bank"),
    ("pengembalian ke rkun",    "", "5009",    "Bank"),
    ("admin bank",              "", "5058",    "Bank"),
    ("biaya administrasi",      "", "5058",    "Bank"),
    ("tarik tunai",             "", "5000",    "Kas"),
    ("penarikan tunai",         "", "5000",    "Kas"),
    ("pergeseran uang",         "", "100602",  "Bank"),  # PERBAIKAN: 100602 bukan 5000
    ("setoran tunai",           "", "1000",    "Bank"),
    ("penarikan/setor dana",    "", "5000",    "Bank"),
]

# Transaksi yang TIDAK butuh kode kegiatan (hanya kode sandi rekening)
NON_BELANJA = {"saldo", "bunga", "pajak", "admin", "tarik tunai",
               "pergeseran", "setoran", "penarikan", "transfer bop"}

# Kata kunci di uraian yang menandakan baris saldo awal bulan
SALDO_AWAL = ("saldo bank bulan", "saldo tunai bulan")


# ===== LOAD REFERENSI =====
def load_kb():
    with open(KB_EXACT, encoding="utf-8") as f:
        data = json.load(f)
    if isinstance(data, list):
        exact = {entry["uraian"].strip().lower(): entry for entry in data if entry.get("uraian")}
    else:
        exact = {k.strip().lower(): v for k, v in data.items()}
    with open(KB_KEYWORDS, encoding="utf-8") as f:
        kw = json.load(f)
    return exact, kw


def load_kode_belanja():
    """Kumpulan kode valid dari master Kode Belanja 2027.

    Master menyimpan kode kegiatan (sheet 'Kode Standar') dan kode
    rekening (sheet 'Kode Barjas' / 'Kode Belanja Modal') di sheet
    TERPISAH, jadi tidak bisa dicek sebagai pasangan (keg, rek).
    Return: (set_kegiatan, set_rekening)
    """
    wb = openpyxl.load_workbook(KODE_BELANJA, data_only=True)
    kegiatan, rekening = set(), set()
    for name in wb.sheetnames:
        ws = wb[name]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if len(row) < 2 or not row[1]:
                continue
            code = str(row[1]).strip()
            if not re.fullmatch(r"[\d.]+", code):
                continue
            code = code.rstrip(".")
            # Kode rekening selalu diawali "5." ; kode kegiatan tidak
            if code.startswith("5."):
                rekening.add(code)
            else:
                kegiatan.add(code)
    return kegiatan, rekening


def norm(k):
    return str(k).strip().rstrip(".") if k else ""


# ===== PARSING PDF =====
def _cluster_lines(words, tol=4.0):
    """Kelompokkan kata jadi baris berdasarkan koordinat top."""
    if not words:
        return []
    words = sorted(words, key=lambda w: (w["top"], w["x0"]))
    lines, cur, base = [], [], None
    for w in words:
        if base is None or abs(w["top"] - base) <= tol:
            cur.append(w)
            base = w["top"] if base is None else base
        else:
            lines.append(sorted(cur, key=lambda x: x["x0"]))
            cur, base = [w], w["top"]
    if cur:
        lines.append(sorted(cur, key=lambda x: x["x0"]))
    return lines


def _by_col(line):
    """Pisahkan kata per kolom berdasarkan posisi x."""
    col = {"tanggal": [], "keg": [], "rek": [], "bukti": [],
           "uraian": [], "masuk": [], "keluar": [], "saldo": []}
    for w in line:
        x, t = w["x0"], w["text"].strip()
        if not t:
            continue
        if x < 62:      col["tanggal"].append(t)
        elif x < 128:   col["keg"].append(t)
        elif x < 180:   col["rek"].append(t)
        elif x < 232:   col["bukti"].append(t)
        elif x < 460:   col["uraian"].append(t)
        elif x < 685:   col["masuk"].append(t)
        elif x < 752:   col["keluar"].append(t)
        else:           col["saldo"].append(t)
    return {k: " ".join(v).strip() for k, v in col.items()}


def _to_int(s):
    if not s:
        return 0
    d = re.sub(r"[^\d]", "", str(s))
    return int(d) if d else 0


def _is_fragment(c):
    """Baris potongan kode (tanpa tanggal/uraian/bukti, tanpa angka rupiah).

    Di PDF ARKAS, kode rekening/kegiatan yang panjang dicetak terbelah
    menjadi dua baris: potongan awal tepat DI ATAS baris transaksi,
    potongan akhir tepat DI BAWAH baris transaksi.
    """
    if c["tanggal"] or c["uraian"] or c["bukti"]:
        return False
    if c["masuk"] or c["keluar"] or c["saldo"]:
        return False
    return bool(c["keg"] or c["rek"])


def parse_pdf(path, bulan_nama):
    """Ekstrak transaksi dari satu PDF ARKAS."""
    out = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            words = page.extract_words(x_tolerance=1.5, y_tolerance=1.5,
                                       keep_blank_chars=False)

            # Kumpulkan tiap baris + posisi vertikal (top) tertingginya
            recs = []
            for line in _cluster_lines(words):
                top = min(w["top"] for w in line)
                recs.append((top, _by_col(line)))

            # Pisahkan baris UTAMA (ada tanggal) dan baris POTONGAN kode
            mains, frags = [], []
            for top, c in recs:
                if re.fullmatch(r"\d{1,2}[-/]\d{1,2}[-/]\d{2,4}", c["tanggal"]):
                    mains.append({"top": top, "c": c,
                                  "pre_keg": "", "post_keg": "",
                                  "pre_rek": "", "post_rek": ""})
                elif _is_fragment(c):
                    frags.append((top, c))

            # Tempelkan setiap potongan ke baris utama TERDEKAT.
            # Potongan di atas baris  -> awalan (pre)
            # Potongan di bawah baris -> akhiran (post)
            for ftop, fc in frags:
                if not mains:
                    continue
                j = min(range(len(mains)),
                        key=lambda i: abs(mains[i]["top"] - ftop))
                if abs(mains[j]["top"] - ftop) > 12:
                    continue
                side = "pre" if ftop < mains[j]["top"] else "post"
                m = mains[j]
                if fc["keg"] and fc["rek"]:
                    m[f"{side}_keg"] += fc["keg"]
                    m[f"{side}_rek"] += fc["rek"]
                elif fc["keg"]:
                    m[f"{side}_keg"] += fc["keg"]
                else:
                    m[f"{side}_rek"] += fc["rek"]

            for m in mains:
                c = m["c"]
                tgl = c["tanggal"]
                uraian = c["uraian"]
                if not uraian:
                    continue

                low = uraian.lower()
                # Buang header / footer / baris total
                if any(s in low for s in (
                        "buku kas", "bustanul", "halaman", "npsn",
                        "nama sekolah", "sumber dana", "kabupaten",
                        "provinsi", "menyetujui", "kepala sekolah",
                        "bendahara", "nip.", "jumlah")):
                    continue
                if uraian.strip().upper() == "JUMLAH":
                    continue

                # Gabung potongan atas + isi baris utama + potongan bawah
                keg = (m["pre_keg"] + c["keg"] + m["post_keg"]).replace(" ", "")
                rek = (m["pre_rek"] + c["rek"] + m["post_rek"]).replace(" ", "")

                out.append({
                    "bulan": bulan_nama,
                    "tanggal": tgl,
                    "uraian": uraian,
                    "penerimaan": _to_int(c["masuk"]),
                    "pengeluaran": _to_int(c["keluar"]),
                    "no_bukti": c["bukti"],
                    "kode_kegiatan_pdf": norm(keg),
                    "kode_rekening_pdf": norm(rek),
                })
    return out


# ===== PENENTUAN KODE =====
def kode_sandi(uraian):
    """Cek apakah baris ini termasuk transaksi non-belanja berkode sandi."""
    u = uraian.strip().lower()
    for kw, keg, rek, kat in KODE_SANDI:
        if kw in u:
            return keg, rek, kat, f"kode-sandi:{kw}"
    return None


def kode_belanja(uraian, exact, kw, valid):
    u = uraian.strip().lower()
    if u in exact:
        e = exact[u]
        return norm(e["keg"]), norm(e["rek"]), f"kb-exact"
    best = None
    for kws, keg, rek in kw:
        for k in kws:
            if k.lower() in u and (best is None or len(k) > best[0]):
                best = (len(k), norm(keg), norm(rek), k)
    if best:
        return best[1], best[2], f"kb-keyword:{best[3]}"
    return "", "", ""


def tentukan_kode(t, exact, kw, valid):
    """Prioritas: kode sandi -> kode dari PDF -> knowledge base -> kosong.
    Returns: (kode_kegiatan, kode_rekening, kategori, sumber_kode, penerimaan_override, pengeluaran_override)
    Where overrides are None unless exact match provides corrected amounts.
    """
    kegiatan_valid, rekening_valid = valid

    # 1. Kode sandi (saldo, bunga, pajak, tarik tunai, pergeseran)
    sandi = kode_sandi(t["uraian"])
    if sandi:
        keg, rek, kat, src = sandi
        return keg, rek, kat, src, None, None

    # 2. Kode langsung dari PDF ARKAS (paling akurat)
    keg = norm(t["kode_kegiatan_pdf"])
    rek = norm(t["kode_rekening_pdf"])
    if rek and rek in rekening_valid:
        if keg and keg not in kegiatan_valid:
            keg = ""   # kegiatan tak dikenal -> biarkan kosong, rekening tetap
        kat = "Bank" if rek in ("6110702",) else "Kas"
        return keg, rek, kat, "pdf-arkas", None, None

    # 3. Knowledge base hasil pembiasaan
    u = t["uraian"].strip().lower()
    if u in exact:
        e = exact[u]
        masuk = e.get("penerimaan", e.get("masuk"))
        keluar = e.get("pengeluaran", e.get("keluar"))
        return norm(e["kode_kegiatan"]), norm(e["kode_rekening"]), e.get("kategori") or "Kas", "kb-exact", masuk, keluar
    
    best = None
    for kws, keg, rek in kw:
        for k in kws:
            if k.lower() in u and (best is None or len(k) > best[0]):
                best = (len(k), norm(keg), norm(rek), k)
    if best:
        return best[1], best[2], "Kas", f"kb-keyword:{best[3]}", None, None

    return "", "", "Kas", "KOSONG-PERIKSA-MANUAL", None, None


# ===== MAIN =====
def main():
    print("=" * 68)
    print(" ARKAS PDF -> TRANSAKSI BKU  (Tahap 1: Jan-Jun / Tahap 2: Jul-Des)")
    print("=" * 68)

    if not os.path.isdir(SAMPLE_DIR):
        print(f"[ERROR] Folder sample/ tidak ditemukan: {SAMPLE_DIR}")
        sys.exit(1)

    exact, kw = load_kb()
    valid = load_kode_belanja()
    print(f"Referensi : KB exact {len(exact)} | KB keyword {len(kw)} | "
          f"Kode kegiatan {len(valid[0])} | Kode rekening {len(valid[1])}")

    pdfs = sorted(f for f in os.listdir(SAMPLE_DIR) if f.lower().endswith(".pdf"))
    if not pdfs:
        print("[ERROR] Tidak ada PDF di folder sample/")
        sys.exit(1)

    # --- Baca semua PDF, urutkan bulan tua -> muda ---
    raw = []
    for f in pdfs:
        bulan = os.path.splitext(f)[0].strip().capitalize()
        if bulan.lower() not in BULAN_MAP:
            print(f"  [lewati] {f} (nama file bukan nama bulan)")
            continue
        tx = parse_pdf(os.path.join(SAMPLE_DIR, f), bulan)
        raw.append((BULAN_MAP[bulan.lower()], bulan, f, tx))
        print(f"  {f:18s} -> {len(tx):3d} baris")

    raw.sort(key=lambda x: x[0])

    # --- Buang saldo awal bulan ke-2 dst (biar tidak dobel) ---
    semua = []
    for pos, (bidx, bulan, f, tx) in enumerate(raw):
        if pos == 0:
            semua.extend(tx)
            continue
        dibuang = 0
        for t in tx:
            if any(s in t["uraian"].lower() for s in SALDO_AWAL):
                dibuang += 1
                continue
            semua.append(t)
        if dibuang:
            print(f"  {f:18s} : {dibuang} baris saldo awal dilewati (sudah ada di bulan sebelumnya)")

    print(f"\nTotal transaksi : {len(semua)}")

    # --- Pemberian kode ---
    for t in semua:
        keg, rek, kat, src, ov_masuk, ov_keluar = tentukan_kode(t, exact, kw, valid)
        t["kode_kegiatan"] = keg
        t["kode_rekening"] = rek
        t["kategori"] = kat
        t["sumber_kode"] = src
        if ov_masuk is not None: t["penerimaan"] = ov_masuk
        if ov_keluar is not None: t["pengeluaran"] = ov_keluar

    # PPh (PPh 21/23, setor & terima) TIDAK dimasukkan ke BKU.
    # Sekolah hanya menyetor/menerima di rekap ARKAS; BKU manual tidak mencatatnya.
    sebelum = len(semua)
    semua = [t for t in semua
             if not re.search(r"\bpph\s*(21|23|22|24|4[,.]?2)?\b", t["uraian"].lower())
             and not t["uraian"].lower().startswith("terima pph")
             and not t["uraian"].lower().startswith("setor pph")]
    dibuang_pph = sebelum - len(semua)
    if dibuang_pph:
        print(f"\n  PPH dibuang (tidak dicatat di BKU) : {dibuang_pph} baris")

    # --- Koreksi kode rekening yang di PDF berbeda dari acuan BKU ---
    REK_OVERRIDE = {
        "air mineral galon": ("5.1.02.01.01.0053", "06.05.10"),
        "paku":              ("5.1.02.01.01.0012", "06.05.10"),
    }
    for t in semua:
        k = t["uraian"].strip().lower()
        if k in REK_OVERRIDE:
            t["kode_rekening"], keg_baru = REK_OVERRIDE[k]
            if not t["kode_kegiatan"]:
                t["kode_kegiatan"] = keg_baru

    # --- Normalisasi uraian agar sama dengan BKU acuan ---
    BULAN_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni",
                "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
    NAMA_NORMAL = {
        "tissue 2 play": "Tissue-Tissue 2 ply",
        "tissue-tissue 2 ply": "Tissue-Tissue 2 ply",
        "kertas lipat": "Kertas Lipat",
        "kerrtas lipat": "Kertas Lipat",
        "langganan internet / wifi": "Langganan Internet/Wifi",
        "langganan internet/wifi": "Langganan Internet/Wifi",
        "komsatun": "Honor Komsatun",
        "nurul awaliyah": "Honor Nurul Awaliyah",
    }
    for t in semua:
        u = t["uraian"].strip()
        # buang nomor rekening dalam kurung, mis. "KOMSATUN (1560757660300023)"
        u_clean = re.sub(r"\s*\([0-9]{6,}\)\s*", " ", u).strip()
        u_clean = re.sub(r"\s+", " ", u_clean)
        ul_clean = u_clean.lower()
        # cek nama normalisasi dulu
        if ul_clean in NAMA_NORMAL:
            u_clean = NAMA_NORMAL[ul_clean]
            ul_clean = u_clean.lower()  # update setelah normalisasi
        # honor pegawai: tambahkan "Bulan <bulan>" kalau belum ada
        if re.match(r"^(honor|gaji|upah)\b", ul_clean) and "bulan" not in ul_clean:
            bln = BULAN_ID[BULAN_MAP[t["bulan"].lower()] - 1]
            u_clean = f"{u_clean} Bulan {bln}"
        if "bunga bank" == ul_clean:
            u_clean = "Bunga Bank"
        if ul_clean.startswith("pajak bunga"):
            u_clean = "Pajak Bunga Bank"
        t["uraian"] = u_clean

    # --- Pajak Bunga = Bunga Bank pada bulan yang sama (acuan BKU) ---
    bunga_per_bulan = {}
    for t in semua:
        if t["uraian"].lower() == "bunga bank" and (t["penerimaan"] or 0) > 0:
            bunga_per_bulan[t["bulan"].lower()] = t["penerimaan"]
    for t in semua:
        if t["uraian"].lower().startswith("pajak bunga"):
            nominal = bunga_per_bulan.get(t["bulan"].lower())
            if nominal:
                t["pengeluaran"] = nominal
                t["penerimaan"] = 0

    # --- Bagi per tahap ---
    tahap1 = [t for t in semua if 1 <= BULAN_MAP[t["bulan"].lower()] <= 6]
    tahap2 = [t for t in semua if 7 <= BULAN_MAP[t["bulan"].lower()] <= 12]

    # --- Tulis Excel ---
    def tulis(txns, path, label):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Transaksi"
        ws.append(["TANGGAL", "URAIAN", "PENERIMAAN", "PENGELUARAN",
                   "KATEGORI", "NO_BUKTI", "NTPN",
                   "KODE_KEGIATAN", "KODE_REKENING", "SUMBER"])
        for t in txns:
            ws.append([t["tanggal"], t["uraian"], t["penerimaan"],
                       t["pengeluaran"], t["kategori"], t["no_bukti"], "",
                       t["kode_kegiatan"], t["kode_rekening"], t["sumber_kode"]])
        # lebar kolom biar enak dibaca
        for col, w in zip("ABCDEFGHIJ", [12, 46, 14, 14, 10, 10, 10, 14, 22, 26]):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        wb.save(path)
        print(f"\n  {label} -> {os.path.basename(path)}  ({len(txns)} baris)")

    tulis(tahap1, OUT_TAHAP1, "TAHAP 1 (Jan-Jun)")
    tulis(tahap2, OUT_TAHAP2, "TAHAP 2 (Jul-Des)")

    # --- Laporan ---
    for txns, label in ((tahap1, "TAHAP 1"), (tahap2, "TAHAP 2")):
        if not txns:
            continue
        sandi = sum(1 for t in txns if t["sumber_kode"].startswith("kode-sandi"))
        pdfc = sum(1 for t in txns if t["sumber_kode"].startswith("pdf-arkas"))
        kbc = sum(1 for t in txns if t["sumber_kode"].startswith("kb-"))
        kosong = [t for t in txns if t["sumber_kode"].startswith("KOSONG")]
        print(f"\n{label}: {len(txns)} baris")
        print(f"   kode sandi (saldo/bunga/pajak/tarik) : {sandi}")
        print(f"   kode dari PDF ARKAS                  : {pdfc}")
        print(f"   kode dari knowledge base             : {kbc}")
        print(f"   PERLU DIPERIKSA MANUAL               : {len(kosong)}")
        for t in kosong:
            print(f"      - {t['bulan']} {t['tanggal']} | {t['uraian'][:50]}")

    print("\n" + "=" * 68)
    print(" SELESAI.")
    print(" Langkah berikutnya:")
    print("   1. Buka transaksi_tahap1.xlsx (atau tahap2), cek kolom SUMBER")
    print("   2. Kalau sudah benar -> simpan sebagai 'transaksi_input.xlsx'")
    print("   3. Jalankan JALANKAN_BKU.bat")
    print("=" * 68)


if __name__ == "__main__":
    main()