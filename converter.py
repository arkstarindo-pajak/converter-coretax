"""Inti konversi CSV e-Faktur -> Excel upload Coretax (sheet Faktur + DetailFaktur).

Template diedit di level XML supaya dropdown (data validation) dan sheet
REF/Keterangan tetap utuh. Jangan buka-simpan hasilnya dengan openpyxl.
"""
import csv
import datetime
import io
import re
import warnings
import zipfile
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import load_workbook

warnings.filterwarnings("ignore")

TEMPLATE = Path(__file__).parent / "assets" / "template_coretax.xlsx"
BULAN = ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI",
         "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"]


def norm(s):
    return re.sub(r"\s+", " ", str(s)).strip().lower()


def q2(x):
    return float(Decimal(x).quantize(Decimal("0.01"), ROUND_HALF_UP))


def num(x):
    x = float(x)
    return str(int(x)) if x == int(x) else repr(x)


def S(ref, val, style=None):
    st = f' s="{style}"' if style is not None else ""
    return f'<c r="{ref}"{st} t="inlineStr"><is><t xml:space="preserve">{escape(val)}</t></is></c>'


def N(ref, val, style=None, f=None):
    st = f' s="{style}"' if style is not None else ""
    ff = f"<f>{f}</f>" if f else ""
    return f'<c r="{ref}"{st}>{ff}<v>{num(val)}</v></c>'


def E(ref, style):
    return f'<c r="{ref}" s="{style}"/>'


def normalize_npwp(s):
    """Kembalikan NPWP 16 digit. 15 digit diberi 0 di depan. Selain itu ValueError."""
    d = re.sub(r"[\s.\-]", "", str(s))
    if re.fullmatch(r"\d{16}", d):
        return d
    if re.fullmatch(r"\d{15}", d):
        return "0" + d
    raise ValueError("NPWP harus 16 digit (atau 15 digit lama).")


def read_barang(xlsx_bytes):
    """Baca rekap kode barang: kolom NAMA BARANG, Kode Barang Jasa, QTY/KARTON."""
    ws = load_workbook(io.BytesIO(xlsx_bytes), data_only=True).active
    barang = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r or not r[0] or len(r) < 3:
            continue
        if r[1] is None or r[2] is None:
            continue
        barang[norm(r[0])] = (str(r[1]).strip(), int(r[2]))
    if not barang:
        raise ValueError("Rekap kode barang kosong atau formatnya tidak sesuai "
                         "(kolom: NAMA BARANG, Kode Barang Jasa, QTY/KARTON).")
    return barang


def read_master(csv_bytes):
    """Master pembeli opsional: kolom nama,npwp."""
    master = {}
    text = csv_bytes.decode("utf-8-sig")
    for r in csv.DictReader(io.StringIO(text, newline="")):
        if r.get("nama") and r.get("npwp"):
            master[norm(r["nama"])] = r["npwp"].strip()
    return master


def parse_efaktur(csv_bytes):
    try:
        text = csv_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = csv_bytes.decode("latin-1")
    rows = list(csv.reader(io.StringIO(text, newline="")))
    fakturs = []
    for r in rows:
        if r and r[0] == "FK" and r[1] != "KD_JENIS_TRANSAKSI":
            fakturs.append({"h": r, "items": []})
        elif r and r[0] == "OF" and r[1] != "KODE_OBJEK" and fakturs:
            fakturs[-1]["items"].append(r)
    if not fakturs:
        raise ValueError("Tidak ada baris FK pada CSV. Pastikan ini CSV e-Faktur.")
    return fakturs


@dataclass
class Result:
    xlsx: bytes | None = None
    filename: str = ""
    n_faktur: int = 0
    report: list = field(default_factory=list)
    notes: list = field(default_factory=list)
    missing_barang: dict = field(default_factory=dict)  # norm -> nama asli
    bad_npwp: dict = field(default_factory=dict)        # norm -> nama pembeli

    @property
    def ok(self):
        return self.xlsx is not None


def convert(csv_bytes, barang, seller_npwp, master=None, threshold=Decimal("120000"),
            barang_extra=None, npwp_extra=None):
    """Konversi. barang/master/extra memakai kunci norm(nama).

    barang_extra: {norm(nama): (kode, qty_karton)} tambahan dari pengguna.
    npwp_extra:   {norm(nama pembeli): npwp} tambahan dari pengguna.
    Jika ada masalah, Result.xlsx None dan missing_barang/bad_npwp terisi.
    """
    seller = normalize_npwp(seller_npwp)
    barang = {**barang, **(barang_extra or {})}
    master = {**(master or {}), **(npwp_extra or {})}
    threshold = Decimal(threshold)
    fakturs = parse_efaktur(csv_bytes)

    res = Result(n_faktur=len(fakturs))
    frows, drows, dates = [], [], set()
    dr = 2
    for i, fk in enumerate(fakturs, 1):
        h = fk["h"]
        r = 3 + i
        d, m, y = map(int, h[6].split("/"))
        dates.add((y, m, d))
        serial = (datetime.date(y, m, d) - datetime.date(1899, 12, 30)).days
        npwp = h[7].strip()
        if not re.fullmatch(r"\d{16}", npwp):
            if re.fullmatch(r"\d{15}", npwp):
                npwp = "0" + npwp
            elif norm(h[8]) in master:
                try:
                    npwp = normalize_npwp(master[norm(h[8])])
                    res.notes.append(f"Faktur {i}: NPWP di CSV rusak ({h[7]}), memakai master untuk {h[8]}")
                except ValueError:
                    res.bad_npwp[norm(h[8])] = h[8]
                    npwp = "0" * 16
            else:
                res.bad_npwp[norm(h[8])] = h[8]
                npwp = "0" * 16
        frows.append(
            f'<row r="{r}" spans="1:18">' + S(f"A{r}", str(i), 6) + N(f"B{r}", serial, 32)
            + S(f"C{r}", "Normal", 7) + S(f"D{r}", h[1].strip().zfill(2), 8)
            + E(f"E{r}", 8) + E(f"F{r}", 8) + E(f"G{r}", 8) + S(f"H{r}", h[18]) + E(f"I{r}", 8)
            + S(f"J{r}", seller + "000000", 8) + S(f"K{r}", npwp) + S(f"L{r}", "TIN", 8)
            + S(f"M{r}", "IDN", 8) + S(f"N{r}", "-", 8) + S(f"O{r}", h[8], 8)
            + S(f"P{r}", h[9], 8) + E(f"Q{r}", 9) + S(f"R{r}", npwp + "000000", 1) + "</row>"
        )
        for it in fk["items"]:
            key = norm(it[2])
            if key not in barang:
                res.missing_barang[key] = it[2].strip()
                continue
            code, n_ = barang[key]
            p, qty, disc = Decimal(it[3]), Decimal(it[4]), Decimal(it[6])
            if p <= threshold:
                price, q, conv = float(p), float(qty), "tetap"
            else:
                price, q, conv = q2(p / n_), float(qty * n_), f"1/{n_}"
            dpp = q * price - float(disc)
            dnl = 11 / 12 * dpp
            ppn = dnl * 12 / 100
            res.report.append({
                "Faktur": i, "Barang": it[2], "Konversi": conv, "Harga satuan": price,
                "Qty": q, "DPP (hitung)": round(dpp, 2), "DPP (CSV)": float(it[7]),
                "PPN (hitung)": round(ppn, 2), "PPN (CSV)": float(it[8]),
                "Selisih DPP": abs(dpp - float(it[7])) > 0.01,
            })
            k = dr
            code_cell = S(f"C{k}", code) if (code.startswith("0") or not code.isdigit()) else N(f"C{k}", int(code))
            drows.append(
                f'<row r="{k}" spans="1:14">' + N(f"A{k}", i) + S(f"B{k}", "A") + code_cell
                + S(f"D{k}", it[2]) + S(f"E{k}", "UM.0021") + N(f"F{k}", price) + N(f"G{k}", q)
                + N(f"H{k}", float(disc)) + N(f"I{k}", dpp, 21, f"G{k}*F{k}-H{k}")
                + N(f"J{k}", dnl, 21, f"11/12*I{k}") + N(f"K{k}", 12)
                + N(f"L{k}", ppn, 21, f"J{k}*K{k}/100") + N(f"M{k}", 0) + N(f"N{k}", 0, 21) + "</row>"
            )
            dr += 1

    if res.missing_barang or res.bad_npwp:
        res.report = []
        return res

    lastF, lastD = 3 + len(fakturs), dr - 1
    if len(dates) == 1:
        y, m, d = next(iter(dates))
        res.filename = f"Faktur_PK_{d:02d}_{BULAN[m - 1]}_{y}_PKP.xlsx"
    else:
        res.filename = "Faktur_PK_PKP.xlsx"

    with zipfile.ZipFile(TEMPLATE) as z:
        names = z.namelist()
        files = {n: z.read(n) for n in names}

    def rewrite(t, keep, newrows, endrow, dim):
        i = t.index("<sheetData>") + 11
        j = t.index("</sheetData>")
        rs = re.findall(r"<row .*?</row>", t[i:j], flags=re.S)
        kept = [x for x in rs if int(re.search(r'r="(\d+)"', x).group(1)) in keep]
        t = t[:i] + "".join(kept) + "".join(newrows) + endrow + t[j:]
        return re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="{dim}"/>', t)

    t1 = files["xl/worksheets/sheet1.xml"].decode("utf-8")
    t1 = rewrite(t1, {1, 3}, frows,
                 f'<row r="{lastF + 1}" spans="1:18"><c r="A{lastF + 1}" s="10" t="s"><v>28</v></c></row>',
                 f"A1:R{lastF + 1}")
    # NPWP penjual di Faktur!C1
    t1 = re.sub(r'<c r="C1" [^>]*>.*?</c>', lambda _m: S("C1", seller, 8), t1, count=1, flags=re.S)
    files["xl/worksheets/sheet1.xml"] = t1.encode("utf-8")

    t2 = files["xl/worksheets/sheet2.xml"].decode("utf-8")
    t2 = rewrite(t2, {1}, drows,
                 f'<row r="{lastD + 1}" spans="1:14"><c r="A{lastD + 1}" t="s"><v>28</v></c></row>',
                 f"A1:N{lastD + 1}")
    t2 = re.sub(r'<autoFilter ref="[^"]*"/>', f'<autoFilter ref="A1:N{lastD}"/>', t2)
    t2 = re.sub(r'sqref="K2:K\d+"', f'sqref="K2:K{lastD}"', t2)
    files["xl/worksheets/sheet2.xml"] = t2.encode("utf-8")

    wbx = files["xl/workbook.xml"].decode("utf-8")
    wbx = re.sub(r"DetailFaktur!\$A\$1:\$N\$\d+", f"DetailFaktur!$A$1:$N${lastD}", wbx)
    wbx = wbx.replace('<calcPr calcId="162913"/>', '<calcPr calcId="162913" fullCalcOnLoad="1"/>')
    files["xl/workbook.xml"] = wbx.encode("utf-8")

    files.pop("xl/calcChain.xml", None)
    ct = files["[Content_Types].xml"].decode("utf-8")
    files["[Content_Types].xml"] = re.sub(r"<Override[^>]*calcChain[^>]*/>", "", ct).encode("utf-8")
    rl = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
    files["xl/_rels/workbook.xml.rels"] = re.sub(r"<Relationship [^>]*calcChain[^>]*/>", "", rl).encode("utf-8")

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", files["[Content_Types].xml"])
        for n in names:
            if n != "[Content_Types].xml" and n in files:
                z.writestr(n, files[n])
    res.xlsx = buf.getvalue()
    return res


def append_barang(xlsx_bytes, rows):
    """Tambahkan baris (nama, kode, qty) ke rekap kode barang milik pengguna."""
    wb = load_workbook(io.BytesIO(xlsx_bytes))
    ws = wb.active
    for nama, kode, qty in rows:
        ws.append([nama, kode, qty])
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
