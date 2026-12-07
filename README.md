# Peramalan Deret Waktu — Metode Dekomposisi Multiplikatif

Aplikasi web interaktif berbasis **Streamlit** untuk melakukan analisis deret waktu dan peramalan menggunakan **Metode Dekomposisi Multiplikatif** ($Y = T \times S \times C \times I$) secara transparan dan langkah demi langkah (Proyek Akhir Mata Kuliah **Bisnis Cerdas**).

Seluruh antarmuka, rumus matematika, tabel perhitungan, evaluasi, kesimpulan otomatis, dan ekspor laporan disajikan dalam **Bahasa Indonesia**.

---

## Struktur Proyek

```text
beijing-dekomposisi/
├── .streamlit/
│   └── config.toml           # Konfigurasi tema terang & server Streamlit
├── data/
│   └── beijing.csv           # Dataset kualitas udara Beijing (43.824 baris per jam, 2010–2014)
├── tests/
│   └── test_decomposition.py # Unit test & uji penerimaan pytest
├── app.py                    # Antarmuka pengguna Streamlit (7 halaman)
├── decomposition.py          # Fungsi murni perhitungan dekomposisi (NumPy/Pandas, tanpa Streamlit)
├── requirements.txt          # Daftar dependensi Python
└── README.md                 # Panduan menjalankan & deploy
```

---

## Fitur Utama

1. **Beranda**: Ringkasan tujuan proyek, kerangka matematis dekomposisi multiplikatif ($Y_t = T_t \times S_t \times C_t \times I_t$), dan informasi dataset.
2. **Data & Pembersihan**:
   - Mendukung pemisah `;` maupun `,` secara otomatis (`dtype=str` lalu konversi numerik manual).
   - Mempertahankan 2.067 nilai kosong `pm2.5` (diabaikan saat agregasi dengan `skipna`).
   - Deteksi & perbaikan otomatis nilai rusak multi-titik akibat ekspor Excel (contoh: `1.466.666.667` $\rightarrow$ `14,67` untuk `TEMP`; `1.029.666.667` $\rightarrow$ `1029,67` untuk `PRES`).
   - Peringatan kelengkapan observasi apabila suatu periode memiliki data valid $< 70\%$ (seperti **Sep 2010**: 468 dari 720 jam).
3. **Eksplorasi**: Grafik garis deret waktu hasil agregasi, boxplot sebaran per musim, histogram distribusi, dan metrik ringkas.
4. **Dekomposisi (Langkah demi Langkah)**:
   - Langkah 1: Moving Average `MA(m)`
   - Langkah 2: Centered Moving Average `CMA`
   - Langkah 3: Tren Linear `CMAT = a + bX` melalui regresi kuadrat terkecil pada `CMA` (lengkap dengan $X$, $X^2$, $XY$, dan baris jumlah)
   - Langkah 4: Faktor Siklis `CF`
   - Langkah 5: `Rasio`, `CFA`, dan Indeks Musiman `SI` ($\sum SI = m$)
   - Langkah 6: Komponen Acak `I` (*Irregular*)
   - Tabel rekapitulasi akhir, grafik 4-panel (Asli, Tren, Musiman, Irregular), dan kesimpulan otomatis.
5. **Evaluasi**: `MSE`, `RMSE`, `MAD`, `MAPE`, `RSFE`, grafik `Tracking Signal` dengan batas kendali $-4$ s.d. $+4$, tabel `Y Aktual vs Fitted`, serta **Uji Holdout** (latih hingga 12 periode sebelum akhir data, uji 12 periode terakhir).
6. **Peramalan**: Proyeksi 1–12 periode ke depan (dengan pilihan $C = 1$ atau $C = \text{nilai } C \text{ terakhir}$), pita rentang wajar $F \times (1 \pm 2 \times SD(I))$, kartu hasil utama 1 periode ke depan, dan kesimpulan otomatis.
7. **Unduh**: Ekspor laporan **Excel multi-sheet (`.xlsx`)** dan berkas **CSV** terpisah.

---

## Cara Menjalankan Secara Lokal

1. Pastikan Python 3.10+ sudah terpasang, lalu masuk ke direktori proyek:
   ```bash
   cd beijing-dekomposisi
   ```
2. (Opsional, disarankan) Buat dan aktifkan virtual environment:
   ```bash
   python -m venv .venv
   # Windows PowerShell:
   .venv\Scripts\Activate.ps1
   # macOS/Linux:
   source .venv/bin/activate
   ```
3. Pasang seluruh dependensi:
   ```bash
   pip install -r requirements.txt
   ```
4. Jalankan uji unit & uji penerimaan `pytest`:
   ```bash
   python -m pytest -v
   ```
5. Jalankan aplikasi Streamlit:
   ```bash
   streamlit run app.py
   ```
6. Buka browser ke alamat lokal yang ditampilkan di terminal (baku: `http://localhost:8501`).

---

## Cara Deploy ke Streamlit Community Cloud

1. Buat repositori baru di **GitHub** (publik atau privat) dan unggah seluruh berkas proyek ini (`app.py`, `decomposition.py`, `requirements.txt`, `README.md`, `.streamlit/config.toml`, `data/beijing.csv`, dan `tests/test_decomposition.py`):
   ```bash
   git init
   git add .
   git commit -m "Proyek akhir Bisnis Cerdas: peramalan dekomposisi multiplikatif"
   git branch -M main
   git remote add origin https://github.com/<username-anda>/<nama-repo>.git
   git push -u origin main
   ```
2. Buka [share.streamlit.io](https://share.streamlit.io/) dan masuk menggunakan akun GitHub Anda.
3. Klik **Create app** $\rightarrow$ pilih **Deploy a public app from GitHub** (atau pilih repositori Anda).
4. Isi konfigurasi deployment:
   - **Repository**: `<username-anda>/<nama-repo>`
   - **Branch**: `main`
   - **Main file path**: `app.py`
5. (Opsional) Di menu **Advanced settings**, pilih **Python 3.11** atau **3.12**.
6. Klik **Deploy!** dan tunggu proses instalasi `requirements.txt` selesai. Aplikasi akan langsung dapat diakses secara daring.
