# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl>=3.1,<4"]
# ///
"""Alat untuk skill dashboard-untung. Jalankan dari folder projek:  uv run <folder skill>/alat.py <arahan>
  sedia                          semak laptop dan buat folder data/ dan siap/
  tengok "data/fail.csv"         tunjuk nama lajur dan contoh isi (maklumat pelanggan disorok)
  tengok "data/fail.csv" "Lajur" senarai semua nilai dalam satu lajur (contoh status), dengan jumlah setiap satu
  bina kedai.json                baca semua fail, buat siap/Dashboard Untung.gs, salin ke clipboard, cetak jumlah
  baris kedai.json 2027-02-01    salin baris dari tarikh tu sahaja, untuk ditampal di bawah tab Data
"""
import csv, datetime as dt, io, json, re, shutil, subprocess, sys
from collections import OrderedDict
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

for s in (sys.stdout, sys.stderr):
    try: s.reconfigure(encoding="utf-8")
    except Exception: pass
SINI = Path(__file__).resolve().parent
SULIT = re.compile(r"name|nama|phone|telefon|tel\b|mobile|e-?mail|address|alamat|recipient|penerima|buyer|pembeli|customer|pelanggan|receiver|ic\b|zip|postcode|poskod|username|message|note", re.I)
PRODUK = re.compile(r"product|produk|item|sku|variation|barang", re.I)
DUIT = re.compile(r"amount|total|jumlah|harga|price|qty|quantity|kuantiti|unit|sales|jualan|refund|kos|cost|fee|bayar", re.I)
BLN = dict(jan=1, feb=2, mac=3, mar=3, apr=4, mei=5, may=5, jun=6, jul=7, ogo=8, aug=8, sep=9, okt=10, oct=10, nov=11, dis=12, dec=12)

def mati(m): print("MASALAH: " + m); sys.exit(1)
def sen(x): return float(Decimal(repr(round(x, 6))).quantize(Decimal("0.01"), ROUND_HALF_UP))
def rm(x): return f"{'-' if x < 0 else ''}RM{abs(x):,.2f}"

def nombor(v):
    """'RM1,234.50', '(20)', '-RM5' jadi nombor. Kosong: None. Tak faham: ValueError."""
    if v is None or isinstance(v, bool): return None
    if isinstance(v, (int, float)): return float(v)
    t = re.sub(r"MYR|RM", "", re.sub(r"[\s\u00a0]", "", str(v)), flags=re.I)
    if t in ("", "-", "--"): return None
    tolak = bool(re.fullmatch(r"\(.*\)", t) or re.match(r"[-\u2212]", t) or re.search(r"[-\u2212]$", t))
    t = re.sub(r"[()\u2212+-]", "", t)
    if re.fullmatch(r"\d{1,3}(\.\d{3})*,\d{1,2}|\d+,\d{1,2}", t): t = t.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(,\d{3})+(\.\d+)?", t): t = t.replace(",", "")
    if not re.fullmatch(r"\d+\.?\d*|\.\d+", t): raise ValueError(str(v))
    return -float(t) if tolak else float(t)

def tarikh(v, susun):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    if isinstance(v, (int, float)): return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    t = str(v).strip().lower()
    try:
        if m := re.match(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", t): return dt.date(int(m[1]), int(m[2]), int(m[3]))
        if m := re.match(r"(\d{1,2})[-/. ](\d{1,2})[-/. ](\d{4}|\d{2})(\D|$)", t):
            a, b = int(m[1]), int(m[2]); a, b = (b, a) if susun == "mdy" else (a, b)
            return dt.date(int(m[3]) + (2000 if len(m[3]) == 2 else 0), b, a)
        if m := re.match(r"(\d{1,2})[-/. ]?([a-z]{3})[a-z]*[-/., ]*(\d{4}|\d{2})(\D|$)", t): return dt.date(int(m[3]) + (2000 if len(m[3]) == 2 else 0), BLN[m[2]], int(m[1]))
        if m := re.match(r"([a-z]{3})[a-z]* (\d{1,2}),? (\d{4})", t): return dt.date(int(m[3]), BLN[m[1]], int(m[2]))
    except (ValueError, KeyError): pass
    raise ValueError(str(v))

def susunan(nilai, fail):
    """5/1 tu 5 Januari atau 1 Mei? Cari bukti dalam fail. Kalau tak ada bukti, tanya, jangan teka."""
    p = [(int(m[1]), int(m[2])) for v in nilai if isinstance(v, str) and (m := re.match(r"\s*(\d{1,2})[-/. ](\d{1,2})[-/. ]\d{2,4}", v))]
    if not p: return "dmy"
    a, b = max(x for x, _ in p) > 12, max(y for _, y in p) > 12
    if a and b: mati(f"{fail}: tarikh bercampur dua susunan (hari dulu dan bulan dulu). Tapis atau betulkan fail tu dulu.")
    if a or b: return "dmy" if a else "mdy"
    mati(f'{fail}: tarikh macam {p[0][0]}/{p[0][1]} boleh jadi dua maksud. Tanya pengguna, lepas tu isi "susunan_tarikh": "dmy" (hari dulu) atau "mdy" (bulan dulu).')

def baca(fail, baris_tajuk=None, helaian=None):
    """Pulang (tajuk, baris). Kesan sendiri baris tajuk kalau ada baris hiasan di atas."""
    p = Path(fail)
    if not p.exists(): mati(f"fail {fail} tak jumpa. Letak fail dalam folder data/.")
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(p, data_only=True)
        ws = wb[helaian] if helaian else max(wb.worksheets, key=lambda w: w.max_row * w.max_column)
        semua = [list(r) for r in ws.iter_rows(values_only=True)]
    elif p.suffix.lower() == ".xls": mati(f"{fail} format Excel lama. Buka dan simpan semula sebagai .xlsx atau .csv.")
    else:
        b = p.read_bytes()
        t = b.decode("utf-16") if b[:2] in (b"\xff\xfe", b"\xfe\xff") else None
        for k in ("utf-8-sig", "cp1252", "latin-1"):
            if t is not None: break
            try: t = b.decode(k)
            except UnicodeDecodeError: pass
        contoh = "\n".join(t.splitlines()[:10]); pisah = max(",;\t|", key=contoh.count)
        semua = [list(r) for r in csv.reader(io.StringIO(t, newline=""), delimiter=pisah)]
    isi = lambda r: sum(1 for x in r if x not in (None, "") and str(x).strip())
    if not semua: mati(f"{fail} kosong.")
    if baris_tajuk is None:
        w = max(isi(r) for r in semua[:30]); baris_tajuk = next(i for i, r in enumerate(semua[:30]) if isi(r) >= max(2, w * .6)) + 1
    tajuk = [str(x).strip() if x not in (None, "") else f"(lajur {i + 1})" for i, x in enumerate(semua[baris_tajuk - 1])]
    return tajuk, [(i + baris_tajuk + 1, r + [None] * (len(tajuk) - len(r))) for i, r in enumerate(semua[baris_tajuk:]) if isi(r)]

def contoh_nilai(beza, terisi):
    """Lajur macam status ada sedikit nilai yang berulang: tunjuk semua. Yang lain: 5 contoh."""
    had = 20 if len(beza) <= 20 and len(beza) < terisi else 5
    return (" | ".join(x[:40] for x in beza[:had]) or "(kosong)") + (f" | ... {len(beza) - had} lagi" if len(beza) > had else "")

def baris_jumlah(r):
    """Baris 'Total' atau 'Jumlah' di hujung fail, bukan jualan."""
    return bool(re.match(r"\s*(total|jumlah|grand)", " ".join(str(x) for x in r if x not in (None, "")), re.I))

def tengok(fail, lajur=None):
    tajuk, baris = baca(fail)
    if lajur is not None:
        if lajur not in tajuk: mati(f'lajur "{lajur}" tak ada. Lajur yang ada: {", ".join(tajuk)}')
        if SULIT.search(lajur) and not PRODUK.search(lajur): mati(f'lajur "{lajur}" disorok, maklumat pelanggan.')
        n = tajuk.index(lajur); kump = OrderedDict()
        for _, r in baris:
            if not baris_jumlah(r): kump.setdefault("(kosong)" if r[n] in (None, "") else str(r[n]).strip(), []).append(r)
        print(f"{fail}, lajur {lajur}: {len(kump)} nilai")
        for nilai, rs in list(kump.items())[:60]:
            jum = []
            for i, t in enumerate(tajuk):
                if i == n or not DUIT.search(t) or re.search(r"\bid\b", t, re.I): continue
                x, tak = [], 0
                for r in rs:
                    try: y = nombor(r[i])
                    except ValueError: tak += 1; continue
                    if y is not None: x.append(y)
                if len(x) > tak: jum.append(f"{t} {sum(x):,.2f}" + (f" ({tak} baris tak difahami, tak dikira)" if tak else ""))
            print(f"- {nilai[:60]}: {len(rs)} baris" + (", " + ", ".join(jum) if jum else ""))
        if len(kump) > 60: print(f"... dan {len(kump) - 60} nilai lagi")
        return
    print(f"{fail}: {len(baris)} baris, {len(tajuk)} lajur. Baris tajuk: {baris[0][0] - 1 if baris else 1}")
    for i, t in enumerate(tajuk):
        v = [str(r[i]).strip() for _, r in baris if r[i] not in (None, "")]
        beza = list(OrderedDict.fromkeys(v)); sorok = SULIT.search(t) and not PRODUK.search(t)
        print(f"- {t}: " + ("(disorok, maklumat pelanggan)" if sorok else contoh_nilai(beza, len(v)) + f"   [{len(v)} terisi, {len(beza)} berbeza]"))

def jumlah_order(bersih, lo):
    """Order yang ada lebih satu baris, dan jualannya sama pada setiap baris: mungkin jumlah order yang diulang."""
    ikut = OrderedDict()
    for x in bersih:
        if x[1][lo] not in (None, "") and (x[4] or 0) > 0: ikut.setdefault(str(x[1][lo]).strip(), []).append(x)
    return [a for a in ikut.values() if len(a) > 1 and len({x[4] for x in a}) == 1]

def agih(ahli):
    """Kira jumlah order sekali, bahagi ikut unit. Baki sen masuk baris terakhir supaya jumlahnya tepat."""
    penuh = ahli[0][4]; berat = [max(x[3] or 0, 0) for x in ahli]
    if not sum(berat): berat = [1] * len(ahli)
    baki = penuh
    for x, b in list(zip(ahli, berat))[:-1]: x[4] = sen(penuh * b / sum(berat)); baki -= x[4]
    ahli[-1][4] = sen(baki)

def kumpul(c):
    """Semua fail jadi baris harian: tarikh + tempat + produk. Nama pelanggan tak pernah dibawa."""
    kum, laporan, nampak = OrderedDict(), [], set()
    def tambah(t, tj, pr, unit, order, jual, kos, iklan):
        k = (t, tj, pr, kos is None and jual not in (None, 0)); x = kum.setdefault(k, [None] * 5)
        for i, v in enumerate((unit, order, jual, kos, iklan)):
            if v is not None: x[i] = round((x[i] or 0) + v, 4)
    for f in c.get("fail", []):
        tajuk, baris = baca(f["fail"], f.get("baris_tajuk"), f.get("helaian"))
        def L(kunci):
            n = f.get(kunci)
            if not n: return None
            if n not in tajuk: mati(f'{f["fail"]}: lajur "{n}" tak ada. Lajur yang ada: {", ".join(tajuk)}')
            return tajuk.index(n)
        lt, ltj, lp, lo, lu, lj, lk, li = map(L, ("tarikh", "tempat_lajur", "produk", "order_id", "unit", "jualan", "kos", "iklan"))
        if lt is None: mati(f'{f["fail"]}: "tarikh" belum diisi.')
        if ltj is None and not f.get("tempat"): mati(f'{f["fail"]}: isi "tempat" (contoh "Shopee") atau "tempat_lajur".')
        if lj is None and li is None: mati(f'{f["fail"]}: isi "jualan" atau "iklan".')
        abai = [(tajuk.index(k) if k in tajuk else mati(f'{f["fail"]}: lajur "{k}" dalam "abaikan" tak ada.'), {str(x).strip().lower() for x in v}) for k, v in f.get("abaikan", {}).items()]
        sus = f.get("susunan_tarikh") or susunan([r[lt] for _, r in baris], f["fail"])
        guna, buang, bukan, rosak, jum, bersih = 0, 0, 0, [], 0.0, []
        for no, r in baris:
            if any(str(r[i]).strip().lower() in v for i, v in abai): buang += 1; continue
            if r[lt] in (None, "") or baris_jumlah(r): bukan += 1; continue
            di = lt
            try:
                t = tarikh(r[lt], sus); angka = []
                for di in (lu, lj, lk, li): angka.append(None if di is None else nombor(r[di]))
                unit, jual, kos, ikl = angka
            except ValueError as e: rosak.append(f"baris {no}, lajur {tajuk[di]}: tak faham \"{e}\""); continue
            if f.get("barang_balik") is False and (jual or 0) < 0: unit = kos = 0.0
            bersih.append([no, r, t, unit, jual, kos, ikl])
        ulang = jumlah_order(bersih, lo) if lo is not None and lj is not None else []
        if f.get("jualan_seorder"):
            if lo is None: mati(f'{f["fail"]}: "jualan_seorder" perlukan "order_id".')
            for ahli in ulang: agih(ahli)
        for no, r, t, unit, jual, kos, ikl in bersih:
            tj = str(r[ltj]).strip() if ltj is not None else f["tempat"]; pr = str(r[lp]).strip() if lp is not None and r[lp] not in (None, "") else ""
            order = None
            if lo is not None and r[lo] not in (None, ""):
                k = (tj, str(r[lo]).strip()); order = 0 if k in nampak or (jual or 0) < 0 else 1
                if order: nampak.add(k)
            elif f.get("satu_baris_satu_order") and (jual or 0) > 0: order = 1
            tambah(t, tj, pr, unit, order, jual, kos, abs(ikl) if ikl is not None else None); guna += 1; jum += jual or 0
        laporan.append(f'{f["fail"]}: {guna} baris diguna, {buang} diabaikan ikut "abaikan", {bukan} baris jumlah atau tanpa tarikh dilangkau, jualan {rm(jum)}, tarikh dibaca {"hari dulu" if sus == "dmy" else "bulan dulu"}')
        if f.get("jualan_seorder"): laporan.append(f"  {len(ulang)} order lebih satu baris: jualan dikira sekali seorder, dibahagi ikut unit")
        elif ulang:
            lebih = sum(a[0][4] * (len(a) - 1) for a in ulang); a = ulang[0]
            laporan.append(f'  PERHATIAN mungkin terkira dua kali: {len(ulang)} order ada lebih satu baris dengan jualan yang sama pada setiap baris (contoh baris {", ".join(str(x[0]) for x in a[:4])}: {rm(a[0][4])}). Kalau {rm(a[0][4])} tu jumlah satu order, jualan terlebih {rm(lebih)}.')
        if rosak: laporan.append(f"  PERHATIAN {len(rosak)} baris ditinggalkan: " + "; ".join(rosak[:5]) + (" ..." if len(rosak) > 5 else ""))
    for b in c.get("baris", []): tambah(tarikh(b["tarikh"], "dmy"), b["tempat"], b.get("produk", ""), b.get("unit"), b.get("order"), b.get("jualan"), b.get("kos"), b.get("iklan"))
    return [[k[0], k[1], k[2], *v] for k, v in sorted(kum.items(), key=lambda x: x[0][:3])], laporan

def jumlah(c, baris):
    """Kiraan kedua, berasingan dari formula Google Sheet, supaya dua-dua boleh dibandingkan."""
    tj = {x["nama"].lower(): x for x in c["tempat_jual"]}; pr = {x["nama"].lower(): x.get("kos_seunit") for x in c.get("produk", [])}; bln = OrderedDict()
    for t, tempat, p, unit, order, jual, kos, ikl in baris:
        b = bln.setdefault(t.strftime("%Y-%m"), dict(jual=0, kos=0, iklan=0, posfi=0, order=0, kurang=0, ikut=OrderedDict())); x = tj.get(tempat.lower()); ada = True
        if kos is None and unit is not None and pr.get(p.lower()) is not None: kos = sen(unit * pr[p.lower()])
        if x is None or any(x.get(k) is None for k in ("fi_persen", "pos_seorder", "bungkus_seorder")): ada = False
        if (jual or 0) != 0 and kos is None: ada = False
        if x: b["posfi"] += sen((jual or 0) * (x.get("fi_persen") or 0) / 100 + (order or 0) * ((x.get("pos_seorder") or 0) + (x.get("bungkus_seorder") or 0)))
        if jual: b["ikut"][tempat] = b["ikut"].get(tempat, 0) + jual
        b["jual"] += jual or 0; b["kos"] += kos or 0; b["iklan"] += ikl or 0; b["order"] += order or 0; b["kurang"] += not ada
    return bln

def salin(teks):
    try:
        if sys.platform == "darwin": subprocess.run(["pbcopy"], input=teks.encode("utf-8"), check=True)
        elif sys.platform == "win32": subprocess.run(["clip"], input=teks.encode("utf-16"), check=True)
        elif shutil.which("wl-copy"): subprocess.run(["wl-copy"], input=teks.encode(), check=True)
        else: return False
        return True
    except Exception: return False

def muat(f):
    p = Path(f)
    if not p.exists(): mati(f"{f} belum ada.")
    try: c = json.loads(p.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e: mati(f"{f} salah tulis di baris {e.lineno}: {e.msg}")
    if not c.get("tempat_jual"): mati('"tempat_jual" kosong. Mesti ada sekurang-kurangnya satu.')
    if len(c["tempat_jual"]) > 8: mati("paling banyak 8 tempat jual.")
    for x in c["tempat_jual"]:
        if x.get("fi_persen") is not None and not 0 <= x["fi_persen"] <= 60: mati(f'fi {x["nama"]} {x["fi_persen"]}% nampak salah. Tulis 8.5 untuk 8.5%.')
    return c

def bina(f):
    c = muat(f); baris, lap = kumpul(c); produk = list(c.get("produk", [])); ada = {x["nama"].lower() for x in produk}
    for r in baris:
        if r[2] and r[2].lower() not in ada: produk.append(dict(nama=r[2], kos_seunit=None)); ada.add(r[2].lower())
    if len(produk) > 200: mati(f"ada {len(produk)} nama produk, had 200. Kumpulkan variasi (saiz, warna) jadi satu nama, atau kosongkan \"produk\" dan guna \"kos\".")
    c["produk"] = produk; pct = lambda v: None if v is None else round(v / 100, 6)
    setup = dict(kedai=c.get("kedai", "Kedai saya"), kosTetap=c.get("kos_tetap_sebulan") or 0, contoh=bool(c.get("contoh")),
                 tempat=[[x["nama"], pct(x.get("fi_persen")), x.get("pos_seorder"), x.get("bungkus_seorder")] for x in c["tempat_jual"]],
                 produk=[[x["nama"], x.get("kos_seunit")] for x in produk], baris=[[r[0].isoformat(), *r[1:]] for r in baris])
    kod = (SINI / "Kod.gs").read_text(encoding="utf-8"); js = json.dumps(setup, ensure_ascii=False, separators=(",", ":")).replace("],[", "],\n[").replace("*/", "* /")
    baru, n = re.subn(r"(/\* SETUP MULA.*?\*/\n)const SETUP = null;", lambda m: m[1] + "const SETUP = " + js + ";", kod, flags=re.S)
    if n != 1: mati("Kod.gs dah berubah, bahagian SETUP tak jumpa.")
    Path("siap").mkdir(exist_ok=True); keluar = Path("siap") / "Dashboard Untung.gs"; keluar.write_text(baru, encoding="utf-8")
    print("\n".join(lap)); print(f"\n{len(baris)} baris untuk tab Data. Jumlah yang patut nampak dalam dashboard (kos tetap {rm(c.get('kos_tetap_sebulan') or 0)} sebulan dah ditolak):")
    tetap = c.get("kos_tetap_sebulan") or 0
    for b, x in jumlah(c, baris).items():
        u = x["jual"] - x["kos"] - x["iklan"] - x["posfi"] - tetap
        print(f'- {b}: jualan {rm(x["jual"])}, kos barang {rm(x["kos"])}, iklan {rm(x["iklan"])}, pos dan fi {rm(x["posfi"])}, untung {rm(u)}, order {x["order"]:.0f}' + (f', {x["kurang"]} baris BELUM LENGKAP' if x["kurang"] else ""))
        if len(x["ikut"]) > 1: print("    jualan ikut tempat: " + ", ".join(f"{k} {rm(v)}" for k, v in x["ikut"].items()))
    tiada = [x["nama"] for x in produk if x.get("kos_seunit") is None]; guna_unit = {r[2].lower() for r in baris if r[6] is None and (r[5] or 0) != 0}
    tiada = [x for x in tiada if x.lower() in guna_unit]
    if tiada: print(f"\nKOS SEUNIT BELUM ADA untuk {len(tiada)} produk: " + ", ".join(tiada[:15]) + (" ..." if len(tiada) > 15 else ""))
    asing = sorted({r[1] for r in baris} - {x["nama"] for x in c["tempat_jual"]}, key=str.lower)
    asing = [a for a in asing if a.lower() not in {x["nama"].lower() for x in c["tempat_jual"]}]
    if asing: print("TEMPAT JUAL TIADA DALAM kedai.json: " + ", ".join(asing))
    print(f"\nFail: {keluar}\n" + ("Dah disalin ke clipboard." if salin(baru) else "Clipboard tak boleh guna. Buka fail tu dan salin semua."))

def baris_baru(f, dari):
    c = muat(f); baris, lap = kumpul(c); mula = tarikh(dari, "dmy"); pilih = [r for r in baris if r[0] >= mula]; print("\n".join(lap))
    if not pilih: mati(f"tak ada baris dari {mula}.")
    teks = "\n".join("\t".join("" if v is None else v.isoformat() if isinstance(v, dt.date) else str(int(v)) if isinstance(v, float) and v == int(v) else str(v) for v in r) for r in pilih)
    Path("siap").mkdir(exist_ok=True); Path("siap/baris-baru.tsv").write_text(teks, encoding="utf-8")
    ada = {x["nama"].lower() for x in c.get("produk", [])}; baru = sorted({r[2] for r in pilih if r[2] and r[2].lower() not in ada})
    print(f"{len(pilih)} baris dari {pilih[0][0]} hingga {pilih[-1][0]}, jualan {rm(sum(r[5] or 0 for r in pilih))}. " + ("Dah disalin ke clipboard." if salin(teks) else "Salin dari siap/baris-baru.tsv."))
    if baru: print("PRODUK BARU, tambah dalam tab Tetapan bersama kos seunit: " + ", ".join(baru))

if __name__ == "__main__":
    a = sys.argv[1:]
    if a[:1] == ["sedia"]:
        import openpyxl
        for d in ("data", "siap"): Path(d).mkdir(exist_ok=True)
        print("SEDIA")
    elif a[:1] == ["tengok"] and len(a) in (2, 3): tengok(*a[1:])
    elif a[:1] == ["bina"] and len(a) == 2: bina(a[1])
    elif a[:1] == ["baris"] and len(a) == 3: baris_baru(a[1], a[2])
    else: print(__doc__); sys.exit(1)
