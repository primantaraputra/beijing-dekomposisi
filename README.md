# Peramalan Kualitas Udara (ISPU) DKI Jakarta — Metode Dekomposisi Multiplikatif

Proyek Akhir Mata Kuliah **Bisnis Cerdas** yang menerapkan **Metode Dekomposisi Multiplikatif** ($Y = T \times S \times C \times I$) secara transparan dan langkah demi langkah menggunakan dataset **Indeks Standar Pencemar Udara (ISPU) DKI Jakarta** (Kaggle: `senadu34/air-quality-index-in-jakarta-2010-2021`).

Proyek ini menyediakan **3 output lengkap yang 100% konsisten angkanya**:
1. **Coding via Google Colab**: [`colab/Dekomposisi_ISPU_Jakarta_Colab.ipynb`](colab/Dekomposisi_ISPU_Jakarta_Colab.ipynb) — [![Open In Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/primantaraputra/beijing-dekomposisi/blob/main/colab/Dekomposisi_ISPU_Jakarta_Colab.ipynb)
2. **Perhitungan Manual Excel**: [`manual/Perhitungan_Manual_Dekomposisi_ISPU_Jakarta.xlsx`](manual/Perhitungan_Manual_Dekomposisi_ISPU_Jakarta.xlsx)
3. **Program Aplikasi Web Streamlit**: [`app.py`](app.py) + [`decomposition.py`](decomposition.py)

Seluruh antarmuka, rumus matematika, tabel perhitungan, evaluasi, kesimpulan otomatis, dan ekspor laporan disajikan dalam **Bahasa Indonesia**.

---

## Struktur Proyek

```text
beijing-dekomposisi/
├── .streamlit/
│   └── config.toml                                    # Konfigurasi tema terang & server Streamlit
├── colab/
│   └── Dekomposisi_ISPU_Jakarta_Colab.ipynb           # Output 1: Notebook siap pakai untuk Google Colab
├── data/
│   ├── ispu_dki_all.csv                               # Gabungan 5 SPKU DKI Jakarta (2021–Feb 2025, 1.520 hari)
│   ├── ispu_dki1.csv                                  # Jakarta Pusat — DKI1 Bundaran HI (2021–Feb 2025)
│   ├── ispu_dki2.csv                                  # Jakarta Utara — DKI2 Kelapa Gading (2021–Feb 2025)
│   ├── ispu_dki3.csv                                  # Jakarta Selatan — DKI3 Jagakarsa (2021–Feb 2025)
│   ├── ispu_dki4.csv                                  # Jakarta Timur — DKI4 Lubang Buaya (2021–Feb 2025)
│   └── ispu_dki5.csv                                  # Jakarta Barat — DKI5 Kebon Jeruk (2021–Feb 2025)
├── manual/
│   └── Perhitungan_Manual_Dekomposisi_ISPU_Jakarta.xlsx # Output 2: Workbook Excel manual berumus + grafik
├── tests/
│   └── test_decomposition.py                          # 12 unit test & uji penerimaan pytest
├── app.py                                             # Output 3: Antarmuka web Streamlit (7 halaman)
├── decomposition.py                                   # Modul perhitungan murni (NumPy/Pandas, tanpa Streamlit)
├── requirements.txt                                   # Daftar dependensi Python
└── README.md                                          # Dokumentasi proyek & panduan deploy
```

---

## Ringkasan Dataset & Hasil Utama (Default: PM2.5 DKI Jakarta, 2021–2024)

- **Sumber Data & Filter Wilayah:** Cakupan dipersempit mulai **2021** dan dapat difilter ke seluruh DKI Jakarta (gabungan 5 SPKU) maupun masing-masing **5 wilayah kota administrasi DKI Jakarta** (`Jakarta Pusat / DKI1 Bundaran HI`, `Jakarta Utara / DKI2 Kelapa Gading`, `Jakarta Selatan / DKI3 Jagakarsa`, `Jakarta Timur / DKI4 Lubang Buaya`, `Jakarta Barat / DKI5 Kebon Jeruk`).
- **Rentang Analisis Default:** **Januari 2021 – Desember 2024** (48 bulan / 4 tahun penuh; 1.457 dari 1.461 hari valid `pm25`, 0 bulan kosong) — slider **Rentang Tahun Analisis** tetap tersedia mulai `2021` s.d. `2025`.
- **Garis Tren Linear ($n_c = 36$ CMA, `X = 0` di Jul 2021):** $CMAT = 94{,}2827 - 0{,}1254X$
- **Pola Musiman (`SI`):** Tertinggi pada **Juli (`1,2619` / +26,2%, musim kemarau)** dan terendah pada **Februari (`0,7685` / -23,2%, puncak musim hujan)**.
- **Akurasi In-Sample ($n = 36$):** `MAPE = 7,08%` (Sangat Akurat), `MSE = 62,27`, `RMSE = 7,89`, `MAD = 6,34`, `Tracking Signal Akhir = 2,26` (dalam batas kendali $-4$ s.d. $+4$).
- **Uji Holdout 12 Bulan (Jan–Des 2024):** `MAPE = 10,69%`, `MSE = 106,56`, `RMSE = 10,32`, `MAD = 7,96`.
- **Proyeksi 2025 ($C = 1$):** Januari 2025 = `71,10` (Sedang; tervalidasi aktual `59,32` masuk rentang wajar `58,50–83,71`), Februari 2025 = `68,31` (aktual `70,46`, error `3,05%`), puncak di Juli 2025 = `111,39` (Tidak Sehat).

---

## Fitur Utama Aplikasi Web (7 Halaman)

1. **Beranda**: Kerangka matematis $Y_t = T_t \times S_t \times C_t \times I_t$, alur 6 tahap, skala kategori ISPU Indonesia (Permen LHK No. 14/2020), dan struktur kolom `ispu_dki_all.csv`.
2. **Data**: Laporan pembersihan otomatis (deteksi pemisah `;`/`,`, penanganan `NA` dengan `skipna=True`, perbaikan angka multi-titik, peringatan kelengkapan `< 70%`) dan pratinjau data.
3. **Eksplorasi**: Grafik deret waktu, boxplot sebaran per bulan, dan histogram distribusi.
4. **Dekomposisi**: Langkah 1 (`MA`) s.d. Langkah 6 (`Irregular`), grafik batang `SI`, pemeriksaan anomali `Irregular`, grafik 4-panel, dan kesimpulan otomatis.
5. **Evaluasi**: `MSE`, `RMSE`, `MAD`, `MAPE`, `RSFE`, `Tracking Signal` ($-4$ s.d. $+4$), dan **Uji Holdout** 12 periode terakhir.
6. **Peramalan**: Proyeksi 1–12 periode ke depan ($C = 1$ atau $C$ terakhir), kategori ISPU, pita rentang wajar $F \times (1 \pm 2 \cdot SD(I))$, serta validasi otomatis terhadap data aktual 2025 yang tersedia.
7. **Unduh**: Ekspor Excel multi-sheet berumus aktif (`.xlsx`) dan 3 berkas CSV terpisah.

---

## Cara Menjalankan Secara Lokal

```powershell
pip install -r requirements.txt
python -m pytest -v
streamlit run app.py
```

## Deploy ke Streamlit Community Cloud

1. Push seluruh berkas ke repositori GitHub (`main`).
2. Buka [share.streamlit.io](https://share.streamlit.io/) → **Create app** → **Deploy a public app from GitHub**.
3. Pilih repository, branch `main`, main file path `app.py`, lalu klik **Deploy!**.
