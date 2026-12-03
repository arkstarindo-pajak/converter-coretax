import hmac, os
import pandas as pd
import streamlit as st
import efaktur_core as core

HERE = os.path.dirname(os.path.abspath(__file__))
A = os.path.join(HERE, 'assets')
TEMPLATE = os.path.join(A, 'template_coretax.xlsx')

st.set_page_config(page_title='CSV e-Faktur → Excel Coretax', page_icon='🧾', layout='wide')


# ---------- gerbang password ----------
def check_password():
    secret = st.secrets.get('APP_PASSWORD', None) if hasattr(st, 'secrets') else None
    if not secret:
        st.error('APP_PASSWORD belum diatur di Secrets. Aplikasi dikunci supaya data faktur tidak terbuka untuk umum.')
        st.stop()
    if st.session_state.get('auth'):
        return
    pw = st.text_input('Password', type='password')
    if pw:
        if hmac.compare_digest(pw, str(secret)):
            st.session_state['auth'] = True
            st.rerun()
        else:
            st.error('Password salah.')
    st.stop()


check_password()

# ---------- data referensi (di sesi) ----------
if 'barang' not in st.session_state:
    st.session_state.barang = core.load_barang(os.path.join(A, 'LIST_DATA_BARANG.xlsx'))
    st.session_state.master = core.load_master(os.path.join(A, 'master_pembeli.csv'))
    st.session_state.added_barang = {}
    st.session_state.added_master = {}
barang, master = st.session_state.barang, st.session_state.master

st.title('🧾 CSV e-Faktur → Excel Coretax')

with st.sidebar:
    st.header('Pengaturan')
    threshold = st.number_input('Batas harga konversi (Rp)', value=120000, step=1000,
                                help='Harga satuan di CSV yang lebih dari batas ini dikonversi dari karton ke satuan. '
                                     'Sama dengan atau di bawah batas: tidak dikonversi.')
    st.caption(f'Daftar barang: {len(barang)} item · Master pembeli: {len(master)} perusahaan')
    up_b = st.file_uploader('Ganti daftar barang (xlsx)', type='xlsx', key='upb',
                            help='Unggah LIST_DATA_BARANG terbaru. Berlaku selama sesi ini.')
    if up_b is not None:
        try:
            st.session_state.barang = barang = core.load_barang(up_b.getvalue())
            st.success(f'Daftar barang dimuat: {len(barang)} item')
        except Exception as e:
            st.error(f'Gagal membaca daftar barang: {e}')
    up_m = st.file_uploader('Ganti master pembeli (csv)', type='csv', key='upm',
                            help='CSV dengan kolom: nama,npwp. Berlaku selama sesi ini.')
    if up_m is not None:
        try:
            st.session_state.master = master = core.load_master(up_m.getvalue())
            st.success(f'Master pembeli dimuat: {len(master)} perusahaan')
        except Exception as e:
            st.error(f'Gagal membaca master pembeli: {e}')
    if st.button('Keluar'):
        st.session_state.clear(); st.rerun()

csv_file = st.file_uploader('Unggah CSV e-Faktur', type='csv')
if csv_file is None:
    st.info('Unggah file CSV e-Faktur untuk mulai.')
    st.stop()

try:
    res = core.build(csv_file.getvalue(), TEMPLATE, barang, master, threshold)
except Exception as e:
    st.error(f'Gagal memproses CSV: {e}')
    st.stop()

# ---------- penyelesaian masalah ----------
if res.missing_barang:
    st.warning(f'{len(res.missing_barang)} nama barang belum ada di daftar barang. Lengkapi lalu proses ulang otomatis.')
    df = pd.DataFrame([{'Nama barang': m['nama'], 'Kode Barang Jasa': '', 'QTY/KARTON': None,
                        'Mirip dengan': '; '.join(m['saran'])} for m in res.missing_barang])
    ed = st.data_editor(df, hide_index=True,
                        disabled=['Nama barang', 'Mirip dengan'], key='ed_barang')
    if st.button('Simpan barang ke sesi ini'):
        n_ok = 0
        for _, r in ed.iterrows():
            kode = str(r['Kode Barang Jasa']).strip()
            qty = r['QTY/KARTON']
            if kode and kode.lower() != 'nan' and pd.notna(qty) and int(qty) > 0:
                barang[core.norm(r['Nama barang'])] = {'nama': r['Nama barang'], 'kode': kode, 'qty': int(qty)}
                st.session_state.added_barang[core.norm(r['Nama barang'])] = barang[core.norm(r['Nama barang'])]
                n_ok += 1
        if n_ok:
            st.rerun()
        else:
            st.error('Isi Kode Barang Jasa dan QTY/KARTON.')

if res.bad_npwp:
    st.warning('NPWP pembeli di CSV rusak (kemungkinan notasi ilmiah dari Excel) dan pembeli belum ada di master.')
    uniq = {}
    for b in res.bad_npwp:
        u = uniq.setdefault(core.norm(b['nama']), {'Faktur': [], 'Nama pembeli': b['nama'], 'Nilai di CSV': b['raw'], 'NPWP 16 digit': ''})
        u['Faktur'].append(str(b['faktur']))
    df = pd.DataFrame([dict(u, Faktur=', '.join(u['Faktur'])) for u in uniq.values()])
    ed2 = st.data_editor(df, hide_index=True,
                         disabled=['Faktur', 'Nama pembeli', 'Nilai di CSV'], key='ed_npwp')
    if st.button('Simpan NPWP ke sesi ini'):
        n_ok, bad = 0, []
        for _, r in ed2.iterrows():
            v = str(r['NPWP 16 digit']).strip()
            if v.isdigit() and len(v) in (15, 16):
                v = v.zfill(16)
                master[core.norm(r['Nama pembeli'])] = {'nama': r['Nama pembeli'], 'npwp': v}
                st.session_state.added_master[core.norm(r['Nama pembeli'])] = master[core.norm(r['Nama pembeli'])]
                n_ok += 1
            elif v:
                bad.append(r['Nama pembeli'])
        if bad:
            st.error('NPWP harus 15 atau 16 digit angka: ' + ', '.join(bad))
        if n_ok:
            st.rerun()

if not res.ok:
    st.stop()

# ---------- hasil ----------
st.success(f'Selesai: {res.n_faktur} faktur, {res.n_baris} baris barang.')
for n in res.notes:
    st.info(n)
st.download_button('⬇️ Unduh Excel Coretax', res.xlsx, file_name=res.filename, type='primary',
                   mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
rep = pd.DataFrame(res.report)
if rep['Beda DPP'].any():
    st.warning('Beberapa baris punya DPP hitungan yang berbeda dari DPP di CSV (selisih > Rp0,01). '
               'DPP di Excel dihitung dari harga total dikurangi diskon, sesuai contoh format. Lihat kolom "Beda DPP".')
st.dataframe(rep, hide_index=True)

# ---------- simpan pembaruan permanen ----------
if st.session_state.added_barang or st.session_state.added_master:
    with st.expander('Simpan penambahan data secara permanen'):
        st.write('Di Streamlit Community Cloud, perubahan dari aplikasi hanya berlaku selama sesi. '
                 'Agar permanen, unduh file di bawah lalu timpa file yang sama di folder `assets/` pada repositori GitHub.')
        if st.session_state.added_barang:
            st.download_button('Unduh LIST_DATA_BARANG.xlsx terbaru', core.barang_to_xlsx(barang),
                               file_name='LIST_DATA_BARANG.xlsx')
        if st.session_state.added_master:
            st.download_button('Unduh master_pembeli.csv terbaru', core.master_to_csv(master),
                               file_name='master_pembeli.csv')
