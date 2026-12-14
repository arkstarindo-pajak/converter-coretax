from decimal import Decimal

import pandas as pd
import streamlit as st

import converter as cv

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="e-Faktur → Coretax", page_icon="🧾", layout="wide")
st.title("🧾 CSV e-Faktur → Excel Coretax")
st.caption("Unggah rekap kode barang, isi NPWP penjual, lalu unggah CSV e-Faktur.")

with st.expander("Pengaturan lanjutan (opsional)"):
    threshold = st.number_input(
        "Batas harga satuan untuk konversi karton (Rp)", min_value=0, value=120000, step=1000,
        help="Harga CSV di atas batas ini dibagi QTY/KARTON dan jumlahnya dikali QTY/KARTON.",
    )
    master_file = st.file_uploader(
        "Master pembeli (CSV kolom: nama,npwp)", type=["csv"], key="master",
        help="Dipakai bila NPWP di CSV e-Faktur rusak (mis. 5.38009E+14).",
    )

c1, c2, c3 = st.columns(3)
with c1:
    st.subheader("1. Rekap kode barang")
    barang_file = st.file_uploader(
        "Excel (.xlsx): NAMA BARANG, Kode Barang Jasa, QTY/KARTON", type=["xlsx"], key="barang"
    )
with c2:
    st.subheader("2. NPWP penjual")
    seller_in = st.text_input("NPWP penjual (16 digit)", placeholder="0000000000000000", max_chars=24)
with c3:
    st.subheader("3. CSV e-Faktur")
    csv_file = st.file_uploader("File CSV e-Faktur", type=["csv"], key="csv")

if not (barang_file and seller_in.strip() and csv_file):
    st.info("Lengkapi ketiga input di atas untuk memulai konversi.")
    st.stop()

# --- validasi input ---------------------------------------------------------
try:
    seller = cv.normalize_npwp(seller_in)
except ValueError as e:
    st.error(f"NPWP penjual tidak valid: {e}")
    st.stop()

try:
    barang_bytes = barang_file.getvalue()
    barang = cv.read_barang(barang_bytes)
except Exception as e:
    st.error(f"Rekap kode barang tidak bisa dibaca: {e}")
    st.stop()

master = {}
if master_file is not None:
    try:
        master = cv.read_master(master_file.getvalue())
    except Exception as e:
        st.error(f"Master pembeli tidak bisa dibaca: {e}")
        st.stop()

csv_bytes = csv_file.getvalue()
args = dict(csv_bytes=csv_bytes, barang=barang, seller_npwp=seller, master=master,
            threshold=Decimal(threshold))


def run(**extra):
    try:
        return cv.convert(**args, **extra)
    except Exception as e:  # CSV rusak, tanggal tidak terbaca, dsb.
        st.error(f"Gagal membaca CSV e-Faktur: {e}")
        st.stop()


res = run()

# --- perbaikan interaktif jika ada masalah -----------------------------------
barang_extra, npwp_extra, added_rows = {}, {}, []

if res.missing_barang:
    st.warning(f"{len(res.missing_barang)} nama barang belum ada di rekap kode barang. "
               "Isi kode dan QTY/KARTON di tabel ini.")
    df = pd.DataFrame({
        "Nama barang": list(res.missing_barang.values()),
        "Kode Barang Jasa": [""] * len(res.missing_barang),
        "QTY/KARTON": [None] * len(res.missing_barang),
    })
    edited = st.data_editor(
        df, key="ed_barang", hide_index=True, use_container_width=True, disabled=["Nama barang"],
        column_config={
            "Kode Barang Jasa": st.column_config.TextColumn(help="Tulis apa adanya, mis. 000000"),
            "QTY/KARTON": st.column_config.NumberColumn(min_value=1, step=1),
        },
    )
    for _, r in edited.iterrows():
        kode = str(r["Kode Barang Jasa"] or "").strip()
        qty = r["QTY/KARTON"]
        if kode and pd.notna(qty) and int(qty) >= 1:
            barang_extra[cv.norm(r["Nama barang"])] = (kode, int(qty))
            added_rows.append((r["Nama barang"], kode, int(qty)))

if res.bad_npwp:
    st.warning(f"NPWP di CSV rusak untuk {len(res.bad_npwp)} pembeli (biasanya akibat Excel). "
               "Isi NPWP 16 digit di tabel ini.")
    dfn = pd.DataFrame({"Nama pembeli": list(res.bad_npwp.values()), "NPWP (16 digit)": [""] * len(res.bad_npwp)})
    edn = st.data_editor(dfn, key="ed_npwp", hide_index=True, use_container_width=True,
                         disabled=["Nama pembeli"])
    for _, r in edn.iterrows():
        v = str(r["NPWP (16 digit)"] or "").strip()
        if v:
            try:
                npwp_extra[cv.norm(r["Nama pembeli"])] = cv.normalize_npwp(v)
            except ValueError:
                st.error(f"NPWP untuk {r['Nama pembeli']} harus 16 digit.")

if barang_extra or npwp_extra:
    res = run(barang_extra=barang_extra, npwp_extra=npwp_extra)

if not res.ok:
    st.stop()

# --- hasil -------------------------------------------------------------------
st.success(f"Selesai: {res.n_faktur} faktur, {len(res.report)} baris barang.")
for n in res.notes:
    st.info(n)

rep = pd.DataFrame(res.report)
if rep["Selisih DPP"].any():
    st.warning("Ada baris dengan selisih DPP lebih dari Rp0,01 dibanding CSV (ditandai di kolom Selisih DPP).")
st.dataframe(rep, hide_index=True, use_container_width=True)

d1, d2 = st.columns(2)
with d1:
    st.download_button("⬇️ Unduh Excel Coretax", data=res.xlsx, file_name=res.filename,
                       mime=XLSX_MIME, type="primary", use_container_width=True)
with d2:
    if added_rows:
        st.download_button(
            "⬇️ Unduh rekap kode barang yang diperbarui",
            data=cv.append_barang(barang_bytes, added_rows),
            file_name=barang_file.name, mime=XLSX_MIME, use_container_width=True,
            help="Berisi barang baru yang barusan Anda isi, supaya tidak perlu mengisi ulang.",
        )
