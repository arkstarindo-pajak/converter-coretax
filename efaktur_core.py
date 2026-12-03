"""Logika konversi CSV e-Faktur -> Excel upload Coretax (tanpa dependensi Streamlit)."""
import csv, datetime, difflib, io, os, re, shutil, tempfile, warnings, zipfile
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from xml.sax.saxutils import escape

warnings.filterwarnings('ignore')
from openpyxl import Workbook, load_workbook

BULAN = ['JANUARI', 'FEBRUARI', 'MARET', 'APRIL', 'MEI', 'JUNI', 'JULI', 'AGUSTUS',
         'SEPTEMBER', 'OKTOBER', 'NOVEMBER', 'DESEMBER']
DEFAULT_THRESHOLD = Decimal('120000')


def norm(s):
    return re.sub(r'\s+', ' ', str(s)).strip().lower()


def _q2(x):
    return float(Decimal(x).quantize(Decimal('0.01'), ROUND_HALF_UP))


def _num(x):
    x = float(x)
    return str(int(x)) if x == int(x) else repr(x)


def _S(ref, val, style=None):
    st = f' s="{style}"' if style is not None else ''
    return f'<c r="{ref}"{st} t="inlineStr"><is><t xml:space="preserve">{escape(val)}</t></is></c>'


def _N(ref, val, style=None, f=None):
    st = f' s="{style}"' if style is not None else ''
    ff = f'<f>{f}</f>' if f else ''
    return f'<c r="{ref}"{st}>{ff}<v>{_num(val)}</v></c>'


def _E(ref, style):
    return f'<c r="{ref}" s="{style}"/>'


# ---------- daftar barang & master pembeli ----------
def load_barang(src):
    """src: path atau bytes xlsx. Mengembalikan {nama_norm: {'nama','kode','qty'}}."""
    f = io.BytesIO(src) if isinstance(src, (bytes, bytearray)) else src
    out = {}
    for r in load_workbook(f).active.iter_rows(min_row=2, values_only=True):
        if r[0] and r[1] is not None and r[2]:
            out[norm(r[0])] = {'nama': str(r[0]).strip(), 'kode': str(r[1]).strip(), 'qty': int(r[2])}
    return out


def load_master(src):
    """src: path atau bytes csv (kolom nama,npwp). Mengembalikan {nama_norm: {'nama','npwp'}}."""
    if isinstance(src, (bytes, bytearray)):
        text = src.decode('utf-8-sig')
    else:
        text = open(src, encoding='utf-8-sig').read()
    out = {}
    for r in csv.DictReader(io.StringIO(text)):
        if r.get('nama') and r.get('npwp'):
            out[norm(r['nama'])] = {'nama': r['nama'].strip(), 'npwp': r['npwp'].strip()}
    return out


def barang_to_xlsx(barang):
    wb = Workbook(); ws = wb.active
    ws.append(['NAMA BARANG ', 'Kode Barang Jasa', 'QTY/KARTON'])
    for v in sorted(barang.values(), key=lambda v: v['nama'].lower()):
        kode = v['kode']
        ws.append([v['nama'], kode if kode.startswith('0') else (int(kode) if kode.isdigit() else kode), v['qty']])
    bio = io.BytesIO(); wb.save(bio); return bio.getvalue()


def master_to_csv(master):
    bio = io.StringIO(); w = csv.writer(bio, lineterminator='\n'); w.writerow(['nama', 'npwp'])
    for v in sorted(master.values(), key=lambda v: v['nama'].lower()):
        w.writerow([v['nama'], v['npwp']])
    return bio.getvalue().encode('utf-8')


# ---------- hasil ----------
@dataclass
class Result:
    xlsx: bytes = None
    filename: str = ''
    n_faktur: int = 0
    n_baris: int = 0
    notes: list = field(default_factory=list)
    report: list = field(default_factory=list)       # list of dict
    missing_barang: list = field(default_factory=list)  # [{'nama','saran':[...]}]
    bad_npwp: list = field(default_factory=list)        # [{'faktur','nama','raw'}]

    @property
    def ok(self):
        return self.xlsx is not None and not self.missing_barang and not self.bad_npwp


def parse_csv(csv_bytes):
    text = csv_bytes.decode('utf-8-sig', errors='replace')
    rows = list(csv.reader(io.StringIO(text)))
    fakturs = []
    for r in rows:
        if not r:
            continue
        if r[0] == 'FK' and r[1] != 'KD_JENIS_TRANSAKSI':
            fakturs.append({'h': r, 'items': []})
        elif r[0] == 'OF' and r[1] != 'KODE_OBJEK' and fakturs:
            fakturs[-1]['items'].append(r)
    return fakturs


def build(csv_bytes, template_path, barang, master, threshold=DEFAULT_THRESHOLD):
    res = Result()
    threshold = Decimal(str(threshold))
    fakturs = parse_csv(csv_bytes)
    if not fakturs:
        raise ValueError('Tidak ada baris FK pada CSV. Pastikan ini CSV e-Faktur.')
    seller = str(load_workbook(template_path)['Faktur']['C1'].value).strip()

    frows, drows, dates, dr = [], [], set(), 2
    seen_missing = set()
    for i, fk in enumerate(fakturs, 1):
        h = fk['h']; r = 3 + i
        d, m, y = map(int, h[6].split('/')); dates.add((y, m, d))
        serial = (datetime.date(y, m, d) - datetime.date(1899, 12, 30)).days
        npwp = h[7].strip()
        if not re.fullmatch(r'\d{16}', npwp):
            if re.fullmatch(r'\d{15}', npwp):
                npwp = '0' + npwp
            elif norm(h[8]) in master:
                res.notes.append(f'Faktur {i}: NPWP di CSV rusak ({h[7]}); memakai master pembeli untuk {h[8].strip()}.')
                npwp = master[norm(h[8])]['npwp']
            else:
                res.bad_npwp.append({'faktur': i, 'nama': h[8].strip(), 'raw': h[7]})
                npwp = '0000000000000000'
        frows.append(f'<row r="{r}" spans="1:18">' + _S(f'A{r}', str(i), 6) + _N(f'B{r}', serial, 32) + _S(f'C{r}', 'Normal', 7)
            + _S(f'D{r}', h[1].strip().zfill(2), 8) + _E(f'E{r}', 8) + _E(f'F{r}', 8) + _E(f'G{r}', 8) + _S(f'H{r}', h[18])
            + _E(f'I{r}', 8) + _S(f'J{r}', seller + '000000', 8) + _S(f'K{r}', npwp) + _S(f'L{r}', 'TIN', 8)
            + _S(f'M{r}', 'IDN', 8) + _S(f'N{r}', '-', 8) + _S(f'O{r}', h[8], 8) + _S(f'P{r}', h[9], 8)
            + _E(f'Q{r}', 9) + _S(f'R{r}', npwp + '000000', 1) + '</row>')
        for it in fk['items']:
            key = norm(it[2])
            if key not in barang:
                if key not in seen_missing:
                    seen_missing.add(key)
                    saran = difflib.get_close_matches(it[2].strip(), [v['nama'] for v in barang.values()], n=3, cutoff=0.6)
                    res.missing_barang.append({'nama': it[2].strip(), 'saran': saran})
                continue
            b = barang[key]; n_ = b['qty']
            p, qty, disc = Decimal(it[3]), Decimal(it[4]), Decimal(it[6])
            if p <= threshold:
                price, q, conv = float(p), float(qty), 'tetap'
            else:
                price, q, conv = _q2(p / n_), float(qty * n_), f'1/{n_}'
            dpp = q * price - float(disc); dnl = 11 / 12 * dpp; ppn = dnl * 12 / 100
            res.report.append({'Faktur': i, 'Barang': it[2].strip(), 'Konversi': conv, 'Harga': price, 'Qty': q,
                               'Diskon': float(disc), 'DPP (hitung)': round(dpp, 2), 'DPP (CSV)': float(it[7]),
                               'PPN (hitung)': round(ppn, 2), 'PPN (CSV)': float(it[8]),
                               'Beda DPP': abs(dpp - float(it[7])) > 0.01})
            k = dr
            kode = b['kode']
            kode_cell = _S(f'C{k}', kode) if (kode.startswith('0') or not kode.isdigit()) else _N(f'C{k}', int(kode))
            drows.append(f'<row r="{k}" spans="1:14">' + _N(f'A{k}', i) + _S(f'B{k}', 'A') + kode_cell + _S(f'D{k}', it[2])
                + _S(f'E{k}', 'UM.0021') + _N(f'F{k}', price) + _N(f'G{k}', q) + _N(f'H{k}', float(disc))
                + _N(f'I{k}', dpp, 21, f'G{k}*F{k}-H{k}') + _N(f'J{k}', dnl, 21, f'11/12*I{k}') + _N(f'K{k}', 12)
                + _N(f'L{k}', ppn, 21, f'J{k}*K{k}/100') + _N(f'M{k}', 0) + _N(f'N{k}', 0, 21) + '</row>')
            dr += 1
    res.n_faktur = len(fakturs); res.n_baris = len(res.report)
    if res.missing_barang or res.bad_npwp:
        return res

    lastF, lastD = 3 + len(fakturs), dr - 1
    if len(dates) == 1:
        y, m, d = next(iter(dates)); res.filename = f'Faktur_PK_{d:02d}_{BULAN[m-1]}_{y}_PKP.xlsx'
    else:
        res.filename = 'Faktur_PK_PKP.xlsx'

    W = tempfile.mkdtemp()
    try:
        with zipfile.ZipFile(template_path) as z:
            z.extractall(W)

        def rewrite(path, keep, newrows, endrow, dim):
            t = open(path, encoding='utf-8').read()
            i = t.index('<sheetData>') + 11; j = t.index('</sheetData>')
            rs = re.findall(r'<row .*?</row>', t[i:j], flags=re.S)
            kept = [x for x in rs if int(re.search(r'r="(\d+)"', x).group(1)) in keep]
            t = t[:i] + ''.join(kept) + ''.join(newrows) + endrow + t[j:]
            return re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="{dim}"/>', t)

        p1 = f'{W}/xl/worksheets/sheet1.xml'; p2 = f'{W}/xl/worksheets/sheet2.xml'
        t1 = rewrite(p1, {1, 3}, frows, f'<row r="{lastF+1}" spans="1:18"><c r="A{lastF+1}" s="10" t="s"><v>28</v></c></row>', f'A1:R{lastF+1}')
        open(p1, 'w', encoding='utf-8').write(t1)
        t2 = rewrite(p2, {1}, drows, f'<row r="{lastD+1}" spans="1:14"><c r="A{lastD+1}" t="s"><v>28</v></c></row>', f'A1:N{lastD+1}')
        t2 = re.sub(r'<autoFilter ref="[^"]*"/>', f'<autoFilter ref="A1:N{lastD}"/>', t2)
        t2 = re.sub(r'sqref="K2:K\d+"', f'sqref="K2:K{lastD}"', t2)
        open(p2, 'w', encoding='utf-8').write(t2)
        pw = f'{W}/xl/workbook.xml'; wbx = open(pw, encoding='utf-8').read()
        wbx = re.sub(r'DetailFaktur!\$A\$1:\$N\$\d+', f'DetailFaktur!$A$1:$N${lastD}', wbx)
        wbx = wbx.replace('<calcPr calcId="162913"/>', '<calcPr calcId="162913" fullCalcOnLoad="1"/>')
        open(pw, 'w', encoding='utf-8').write(wbx)
        cc = f'{W}/xl/calcChain.xml'
        if os.path.exists(cc):
            os.remove(cc)
        pc = f'{W}/[Content_Types].xml'
        ct = open(pc, encoding='utf-8').read()
        open(pc, 'w', encoding='utf-8').write(re.sub(r'<Override[^>]*calcChain[^>]*/>', '', ct))
        pr = f'{W}/xl/_rels/workbook.xml.rels'
        rl = open(pr, encoding='utf-8').read()
        open(pr, 'w', encoding='utf-8').write(re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', rl))
        bio = io.BytesIO()
        with zipfile.ZipFile(bio, 'w', zipfile.ZIP_DEFLATED) as z:
            z.write(pc, '[Content_Types].xml')
            for root, _, fs in os.walk(W):
                for f in fs:
                    full = os.path.join(root, f); arc = os.path.relpath(full, W)
                    if arc != '[Content_Types].xml':
                        z.write(full, arc)
        res.xlsx = bio.getvalue()
    finally:
        shutil.rmtree(W, ignore_errors=True)
    return res
