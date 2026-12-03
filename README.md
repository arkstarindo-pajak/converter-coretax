# CSV e-Faktur → Excel Coretax (Streamlit)

Mengubah CSV e-Faktur menjadi Excel upload Coretax (sheet Faktur + DetailFaktur) dengan aturan yang sama
seperti skill `efaktur-coretax`. Hasil identik dengan contoh format yang diuji.

## Isi
- `app.py` – antarmuka Streamlit (password, unggah CSV, ringkasan, unduh Excel)
- `efaktur_core.py` – logika konversi (tanpa Streamlit, bisa diuji terpisah)
- `assets/template_coretax.xlsx` – template Coretax (NPWP penjual dibaca dari sel C1 sheet Faktur)
- `assets/LIST_DATA_BARANG.xlsx` – nama barang, Kode Barang Jasa, QTY/KARTON
- `assets/master_pembeli.csv` – nama,npwp (cadangan jika NPWP di CSV rusak)

## Deploy ke Streamlit Community Cloud
1. Buat repositori GitHub **privat** dan unggah seluruh isi folder ini (file `.streamlit/secrets.toml` jangan ikut; sudah ada di `.gitignore`).
2. Di share.streamlit.io pilih New app, pilih repositori, branch `main`, dan main file `app.py`.
3. Buka App settings > Secrets, lalu isi:
   ```toml
   APP_PASSWORD = "password-kuat-anda"
   ```
4. (Disarankan) Di App settings > Sharing, batasi akses ke email Anda saja, selain password aplikasi.

Tanpa `APP_PASSWORD`, aplikasi menolak berjalan agar data faktur dan NPWP tidak terbuka untuk umum.

## Menjalankan di komputer sendiri
```bash
pip install -r requirements.txt
mkdir -p .streamlit && cp .streamlit/secrets.toml.example .streamlit/secrets.toml   # lalu ganti passwordnya
streamlit run app.py
```

## Aturan konversi
- Harga satuan CSV **> Rp120.000** → harga dibagi QTY/KARTON, jumlah dikali QTY/KARTON. **≤ Rp120.000** → tidak diubah (batas bisa diubah di sidebar).
- Kode Barang Jasa dan QTY/KARTON dari `LIST_DATA_BARANG.xlsx` (cocok berdasarkan nama barang).
- DPP, DPP Nilai Lain, PPN berupa rumus Excel (DPP = harga × jumlah − diskon).
- Nama barang tak dikenal atau NPWP CSV rusak (mis. `5.38009E+14`): aplikasi berhenti dan meminta Anda melengkapinya.

## Memperbarui data secara permanen
Di Community Cloud, perubahan dari dalam aplikasi hanya berlaku selama sesi. Setelah menambah barang/pembeli di aplikasi,
buka bagian "Simpan penambahan data secara permanen", unduh filenya, lalu timpa file yang sama di folder `assets/` pada
repositori GitHub (aplikasi akan memuat ulang otomatis).
