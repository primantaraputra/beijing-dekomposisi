"""Aplikasi Web Streamlit untuk Peramalan Deret Waktu Menggunakan
Metode Dekomposisi Multiplikatif (Y = T x S x C x I).

Proyek Akhir Mata Kuliah Bisnis Cerdas.
Seluruh antarmuka, label, rumus, dan interpretasi disajikan dalam Bahasa Indonesia.
"""

from __future__ import annotations

import html as html_lib
import importlib
from pathlib import Path
import re
import textwrap
from typing import Any

import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

import decomposition as _decomposition_mod

# Pastikan pembaruan di decomposition.py ikut termuat saat Streamlit hot-reload
importlib.reload(_decomposition_mod)

from decomposition import (
    DEFAULT_FILTER_END_YEAR,
    DEFAULT_FILTER_START_YEAR,
    DEFAULT_HOLDOUT_PERIODS,
    DEFAULT_TRACKING_SIGNAL_LIMIT,
    DEFAULT_VALID_RATIO_THRESHOLD,
    JAKARTA_REGION_DATASETS,
    NAMA_BULAN_ID,
    NAMA_HARI_ID,
    NUMERIC_COLUMNS_JAKARTA,
    SEASON_LENGTH_BY_FREQ,
    aggregate_time_series,
    decompose_multiplicative,
    evaluate_holdout,
    export_results_to_excel,
    filter_by_year_range,
    forecast_decomposition,
    format_angka_id,
    generate_decomposition_summary,
    generate_forecast_summary,
    inspect_irregular_anomalies,
    klasifikasi_ispu,
    load_and_clean_data,
)

DECOMP_FILE_MTIME = str(Path(_decomposition_mod.__file__).stat().st_mtime)
CACHE_SCHEMA_VERSION = f"v8-jakarta-regions-{DECOMP_FILE_MTIME}"

# Konfigurasi halaman wajib di bagian paling atas sebelum komponen Streamlit lain
st.set_page_config(
    page_title="Peramalan ISPU DKI Jakarta | Dekomposisi Multiplikatif",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Palet warna terstruktur (selaras identitas materi Pertemuan 9: Teal & Slate)
WARNA_UTAMA = "#0F766E"
WARNA_SEKUNDER = "#1E40AF"
WARNA_AKSEN = "#D97706"
WARNA_BAHAYA = "#DC2626"
WARNA_NETRAL = "#475569"
WARNA_GRID = "#E2E8F0"
WARNA_PITA = "rgba(217, 119, 6, 0.16)"
WARNA_ZONA_AMAN = "rgba(15, 118, 110, 0.08)"

SATUAN_VARIABEL: dict[str, str] = {
    "pm25": "ISPU",
    "pm10": "ISPU",
    "so2": "ISPU",
    "co": "ISPU",
    "o3": "ISPU",
    "no2": "ISPU",
    "max": "ISPU",
    "pm2.5": "µg/m³",
    "TEMP": "°C",
    "PRES": "hPa",
    "DEWP": "°C",
    "Iws": "m/s",
    "Is": "jam",
    "Ir": "jam",
}

DESKRIPSI_VARIABEL: dict[str, str] = {
    "pm25": "Partikulat Halus PM2.5 (ISPU)",
    "pm10": "Partikulat PM10 (ISPU)",
    "so2": "Sulfur Dioksida SO2 (ISPU)",
    "co": "Karbon Monoksida CO (ISPU)",
    "o3": "Ozon O3 (ISPU)",
    "no2": "Nitrogen Dioksida NO2 (ISPU)",
    "max": "Indeks ISPU Maksimum Harian",
    "pm2.5": "Konsentrasi PM2.5",
    "TEMP": "Suhu udara",
    "PRES": "Tekanan udara",
    "DEWP": "Titik embun",
    "Iws": "Kecepatan angin",
}

DAFTAR_HALAMAN: tuple[str, ...] = (
    "Beranda",
    "Data",
    "Eksplorasi",
    "Dekomposisi",
    "Evaluasi",
    "Peramalan",
    "Unduh",
)

DATA_DIR = Path(__file__).resolve().parent / "data"
DEFAULT_DATA_PATH = DATA_DIR / "ispu_dki_all.csv"


def render_html(html: str) -> None:
    """Merender blok HTML di Streamlit tanpa risiko terurai menjadi blok kode Markdown."""
    compact = "\n".join(baris.strip() for baris in html.splitlines() if baris.strip())
    st.markdown(compact, unsafe_allow_html=True)


def render_summary_box(teks_markdown: str) -> None:
    """Merender kotak kesimpulan dengan konversi penebalan Markdown ke HTML."""
    escaped = html_lib.escape(teks_markdown)
    formatted = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", escaped)
    render_html(f'<div class="summary-box">{formatted}</div>')


def terapkan_gaya_antarmuka() -> None:
    """Menyuntikkan CSS ringan agar kartu metrik, grid, dan teks tidak pernah terpotong."""
    render_html(
        """
        <style>
        .block-container {
            padding-top: 2.75rem;
            padding-bottom: 3rem;
            padding-left: 1.75rem;
            padding-right: 1.75rem;
            max-width: 100%;
        }
        [data-testid="stSidebar"] {
            background-color: #F1F5F9;
            border-right: 1px solid #E2E8F0;
        }
        [data-testid="stMetric"] {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 10px;
            padding: 0.9rem 1rem;
            height: 100%;
        }
        [data-testid="stMetricLabel"],
        [data-testid="stMetricLabel"] > div,
        [data-testid="stMetricLabel"] p {
            font-size: 0.82rem !important;
            color: #475569 !important;
            font-weight: 600 !important;
            white-space: normal !important;
            overflow: visible !important;
            text-overflow: unset !important;
            line-height: 1.35 !important;
        }
        [data-testid="stMetricValue"],
        [data-testid="stMetricValue"] > div {
            font-size: clamp(1.05rem, 1.35vw, 1.38rem) !important;
            color: #0F172A !important;
            font-variant-numeric: tabular-nums;
            white-space: normal !important;
            overflow: visible !important;
            text-overflow: unset !important;
            overflow-wrap: break-word !important;
            line-height: 1.3 !important;
        }
        [data-testid="stMetricDelta"],
        [data-testid="stMetricDelta"] > div {
            white-space: normal !important;
            overflow: visible !important;
            text-overflow: unset !important;
            font-size: 0.8rem !important;
        }
        .context-bar {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-left: 4px solid #0F766E;
            border-radius: 8px;
            padding: 0.7rem 1rem;
            margin-bottom: 1.25rem;
            font-size: 0.88rem;
            color: #334155;
            display: flex;
            flex-wrap: wrap;
            gap: 0.5rem 1.25rem;
            line-height: 1.5;
        }
        .context-item strong {
            color: #0F172A;
        }
        .header-card {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-top: 4px solid #0F766E;
            border-radius: 10px;
            padding: 1.3rem 1.45rem;
            margin-bottom: 1.25rem;
        }
        .header-pill {
            display: inline-block;
            background-color: #CCFBF1;
            color: #0F766E;
            font-size: 0.74rem;
            font-weight: 700;
            letter-spacing: 0.04em;
            text-transform: uppercase;
            padding: 0.24rem 0.7rem;
            border-radius: 999px;
            margin-bottom: 0.6rem;
        }
        .header-title {
            font-size: clamp(1.35rem, 2.1vw, 1.8rem);
            font-weight: 700;
            color: #0F172A;
            margin: 0 0 0.35rem 0;
            line-height: 1.28;
        }
        .header-desc {
            font-size: 0.96rem;
            color: #475569;
            margin: 0;
            line-height: 1.55;
        }
        .flow-grid {
            display: grid;
            grid-template-columns: repeat(3, minmax(0, 1fr));
            gap: 0.85rem;
            margin-top: 0.5rem;
            margin-bottom: 1rem;
        }
        @media (max-width: 960px) {
            .flow-grid {
                grid-template-columns: repeat(2, minmax(0, 1fr));
            }
        }
        @media (max-width: 600px) {
            .flow-grid {
                grid-template-columns: 1fr;
            }
        }
        .flow-card {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-top: 3px solid #0F766E;
            border-radius: 8px;
            padding: 0.85rem 0.95rem;
        }
        .flow-num {
            font-size: 0.75rem;
            font-weight: 700;
            color: #0F766E;
            text-transform: uppercase;
            margin-bottom: 0.22rem;
        }
        .flow-title {
            font-size: 0.95rem;
            font-weight: 700;
            color: #0F172A;
            margin-bottom: 0.28rem;
        }
        .flow-body {
            font-size: 0.85rem;
            color: #475569;
            line-height: 1.5;
        }
        .summary-box {
            background-color: #FFFFFF;
            border: 1px solid #CBD5E1;
            border-left: 4px solid #0F766E;
            border-radius: 8px;
            padding: 1rem 1.2rem;
            margin-top: 0.75rem;
            margin-bottom: 1rem;
            color: #1E293B;
            line-height: 1.65;
        }
        .hero-forecast {
            background-color: #FFFFFF;
            border: 1px solid #CBD5E1;
            border-top: 4px solid #0F766E;
            border-radius: 10px;
            padding: 1.2rem 1.3rem;
            height: 100%;
            overflow-wrap: break-word;
        }
        .hero-label {
            font-size: 0.84rem;
            font-weight: 600;
            color: #475569;
            text-transform: uppercase;
            letter-spacing: 0.03em;
        }
        .hero-value {
            font-size: clamp(1.5rem, 2.3vw, 2.05rem);
            font-weight: 700;
            color: #0F172A;
            font-variant-numeric: tabular-nums;
            margin: 0.28rem 0;
            line-height: 1.25;
        }
        .hero-sub {
            font-size: 0.9rem;
            color: #475569;
            line-height: 1.5;
        }
        .step-header {
            font-size: 1.12rem;
            font-weight: 700;
            color: #0F172A;
            margin-top: 1.25rem;
            margin-bottom: 0.25rem;
        }
        </style>
        """
    )


def layout_plotly_dasar(
    fig: go.Figure,
    tinggi: int = 430,
    legend_bawah: bool = True,
    margin_top: int = 58,
    margin_bottom: int = 72,
) -> go.Figure:
    """Menerapkan tata letak Plotly yang lapang agar judul, legenda, dan label sumbu tidak terpotong."""
    legend_cfg = (
        dict(
            orientation="h",
            yanchor="top",
            y=-0.20,
            xanchor="left",
            x=0,
            bgcolor="rgba(255,255,255,0)",
        )
        if legend_bawah
        else dict(
            orientation="h",
            yanchor="bottom",
            y=1.01,
            xanchor="left",
            x=0,
            bgcolor="rgba(255,255,255,0)",
        )
    )

    fig.update_layout(
        template="plotly_white",
        height=tinggi,
        margin=dict(l=62, r=28, t=margin_top, b=margin_bottom),
        font=dict(family="sans-serif", size=12, color="#0F172A"),
        title=dict(x=0, xanchor="left", y=0.97, yanchor="top"),
        hovermode="x unified",
        legend=legend_cfg,
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
    )
    fig.update_xaxes(showgrid=True, gridcolor=WARNA_GRID, zeroline=False, automargin=True)
    fig.update_yaxes(showgrid=True, gridcolor=WARNA_GRID, zeroline=False, automargin=True)
    return fig


def label_satuan(target_col: str) -> str:
    """Mengembalikan satuan variabel target atau string kosong jika tidak tersedia."""
    return SATUAN_VARIABEL.get(target_col, "")


@st.cache_data(show_spinner="Membaca dan membersihkan dataset default...")
def muat_dataset_default(
    path_str: str, mtime: float, schema_version: str = CACHE_SCHEMA_VERSION
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Membaca dataset default dari disk dengan caching berdasarkan waktu modifikasi."""
    _ = (mtime, schema_version)
    return load_and_clean_data(path_str)


@st.cache_data(show_spinner="Membaca dan membersihkan dataset unggahan...")
def muat_dataset_unggulan(
    file_bytes: bytes, schema_version: str = CACHE_SCHEMA_VERSION
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Membaca dataset CSV unggahan pengguna dengan caching."""
    _ = schema_version
    return load_and_clean_data(file_bytes)


@st.cache_data(show_spinner=False)
def hitung_agregasi_tercache(
    df_clean: pd.DataFrame,
    target_col: str,
    freq: str,
    valid_threshold: float,
) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """Menjalankan agregasi deret waktu dengan cache Streamlit."""
    return aggregate_time_series(
        df_clean,
        target_col=target_col,
        freq=freq,
        valid_threshold=valid_threshold,
    )


@st.cache_data(show_spinner=False)
def hitung_dekomposisi_tercache(
    agg_df: pd.DataFrame,
    season_length: int,
    target_col: str,
    ts_limit: float,
) -> dict[str, Any]:
    """Menjalankan perhitungan dekomposisi multiplikatif dengan cache Streamlit."""
    return decompose_multiplicative(
        agg_df,
        season_length=season_length,
        target_col=target_col,
        tracking_signal_limit=ts_limit,
    )


@st.cache_data(show_spinner=False)
def hitung_holdout_tercache(
    agg_df: pd.DataFrame,
    season_length: int,
    holdout_periods: int,
    cyclic_mode: str,
    freq: str,
    target_col: str,
) -> dict[str, Any]:
    """Menjalankan evaluasi holdout dengan cache Streamlit."""
    return evaluate_holdout(
        agg_df,
        season_length=season_length,
        holdout_periods=holdout_periods,
        cyclic_mode=cyclic_mode,
        freq=freq,
        target_col=target_col,
    )


@st.cache_data(show_spinner=False)
def buat_excel_tercache(
    decomp_result: dict[str, Any],
    forecast_df: pd.DataFrame,
    holdout_result: dict[str, Any],
    cleaning_report: dict[str, Any],
    freq: str,
    cyclic_mode: str,
    region_label: str | None = None,
    schema_version: str = CACHE_SCHEMA_VERSION,
) -> bytes:
    """Menghasilkan file Excel multi-sheet secara ter-cache."""
    _ = schema_version
    return export_results_to_excel(
        decomp_result=decomp_result,
        forecast_df=forecast_df,
        holdout_result=holdout_result,
        cleaning_report=cleaning_report,
        freq=freq,
        cyclic_mode=cyclic_mode,
        region_label=region_label,
    )


def tampilkan_bilah_konteks(
    sumber_label: str,
    target_col: str,
    freq: str,
    season_length: int,
    horizon: int,
    cyclic_mode: str,
    n_periode: int,
    rentang_tahun_label: str = "",
) -> None:
    """Menampilkan bilah informasi ringkas agar pengguna selalu mengetahui konfigurasi aktif."""
    satuan = label_satuan(target_col)
    target_txt = f"{target_col} ({satuan})" if satuan else target_col
    tahun_html = (
        f'<span class="context-item"><strong>Rentang Tahun:</strong> {rentang_tahun_label}</span>'
        if rentang_tahun_label
        else ""
    )
    render_html(
        f"""
        <div class="context-bar">
            <span class="context-item"><strong>Sumber:</strong> {sumber_label}</span>
            {tahun_html}
            <span class="context-item"><strong>Target:</strong> {target_txt}</span>
            <span class="context-item"><strong>Frekuensi:</strong> {freq} (m = {season_length})</span>
            <span class="context-item"><strong>Periode:</strong> {n_periode}</span>
            <span class="context-item"><strong>Horizon:</strong> {horizon} periode</span>
            <span class="context-item"><strong>Siklis:</strong> {cyclic_mode}</span>
        </div>
        """
    )


def halaman_beranda(
    df_active: pd.DataFrame,
    report: dict[str, Any],
    agg_df: pd.DataFrame,
    target_col: str,
    freq: str,
    season_length: int,
    is_default_jakarta: bool,
    year_range: tuple[int, int] | None,
    region_info: dict[str, str] | None = None,
) -> None:
    """Merender halaman Beranda."""
    wilayah_pill = (
        region_info["label"]
        if is_default_jakarta and region_info is not None
        else "Dataset Kustom"
    )
    judul_wilayah = (
        f"ISPU {region_info['wilayah']}"
        if is_default_jakarta and region_info is not None and region_info["kode"] != "ALL"
        else "ISPU DKI Jakarta"
    )
    render_html(
        f"""
        <div class="header-card">
            <div class="header-pill">Bisnis Cerdas • Pertemuan 9: Dekomposisi Time Series • {html_lib.escape(wilayah_pill)}</div>
            <h1 class="header-title">Peramalan Kualitas Udara ({html_lib.escape(judul_wilayah)}) — Metode Dekomposisi Multiplikatif</h1>
            <p class="header-desc">
                Dasbor analitik langkah demi langkah untuk mengurai pola Tren (T), Musiman (S),
                Siklis (C), dan Irregular (I) pada data Indeks Standar Pencemar Udara (ISPU) DKI Jakarta
                (mulai 2021, mencakup 5 wilayah kota administrasi DKI Jakarta) tanpa ARIMA ataupun kotak hitam.
            </p>
        </div>
        """
    )

    dt_min_act = df_active["tanggal"].min()
    dt_max_act = df_active["tanggal"].max()
    rentang_ringkas = f"{dt_min_act.strftime('%b %Y')} – {dt_max_act.strftime('%b %Y')}"
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Baris Data Aktif", f"{len(df_active):,}".replace(",", "."))
    k2.metric("Rentang Waktu Aktif", rentang_ringkas)
    k3.metric("Periode Agregasi", f"{len(agg_df)} ({freq})")
    k4.metric(
        "Target Aktif",
        f"{target_col} ({label_satuan(target_col)})" if label_satuan(target_col) else target_col,
    )

    st.markdown("")
    col_kiri, col_kanan = st.columns([1.05, 1.0], gap="large")
    with col_kiri:
        st.subheader("Tujuan dan Konsep Dasar")
        st.write(
            "Metode Dekomposisi adalah analisis terhadap data *time-series* untuk mengidentifikasi "
            "komponen-komponen yang memengaruhi pola data berdasarkan asumsi keterulangan pola historis "
            "(Subagyo, 1986:31)."
        )
        st.write(
            "Aplikasi ini menerapkan **Metode Dekomposisi Multiplikatif** secara transparan "
            "(tanpa ARIMA) pada dataset **Indeks Standar Pencemar Udara (ISPU) DKI Jakarta** dari 5 Stasiun "
            "Pemantau Kualitas Udara (SPKU: Bundaran HI, Kelapa Gading, Jagakarsa, Lubang Buaya, dan Kebon Jeruk), "
            "lengkap dengan pengaturan rentang tahun, variabel polutan, frekuensi (**Bulanan** $m=12$ atau "
            "**Harian** $m=7$), horizon peramalan (1–12 periode), opsi siklis ($C=1$ atau $C$ terakhir), "
            "serta unggah CSV sendiri."
        )

        st.subheader("Ringkasan Dataset Aktif")
        na_target_active = int(df_active[target_col].isna().sum()) if target_col in df_active.columns else 0
        rentang_txt = (
            f" (dipilih rentang **{year_range[0]}–{year_range[1]}** dari total {report['total_rows']:,} baris data 2021–2025)"
            .replace(",", ".")
            if is_default_jakarta and year_range is not None
            else ""
        )
        wilayah_txt = (
            f" pada cakupan **{region_info['label']}**"
            if is_default_jakarta and region_info is not None
            else ""
        )
        st.write(
            f"Sumber aktif{wilayah_txt} memuat **{len(df_active):,}** baris observasi harian "
            f"({dt_min_act.strftime('%d/%m/%Y')} s.d. {dt_max_act.strftime('%d/%m/%Y')}){rentang_txt} "
            f"dan **{report['total_cols']}** kolom asli. Kolom target `{target_col}` memiliki "
            f"**{na_target_active:,}** nilai kosong pada rentang aktif yang dipertahankan dan diabaikan "
            "otomatis (`skipna=True`) saat agregasi."
            .replace(",", ".")
        )
        if is_default_jakarta:
            st.caption(
                "Catatan dataset: Cakupan dataset bawaan dimulai sejak Januari 2021 (saat PM2.5 mulai tercatat "
                "resmi sesuai Permen LHK No. 14/2020) dengan rentang analisis default 2021–2024 (48 bulan penuh). "
                "Gunakan filter Wilayah di sidebar untuk mempersempit analisis ke salah satu dari 5 wilayah DKI Jakarta."
            )

    with col_kanan:
        st.subheader("Model Dekomposisi Multiplikatif")
        st.latex(r"Y_t = T_t \times S_t \times C_t \times I_t")
        st.markdown(
            textwrap.dedent(
                """
                Empat komponen yang diuraikan dari data aktual ($Y_t$):
                - **Tren ($T_t$ / CMAT):** Arah jangka panjang (naik, tetap, atau turun) dari regresi linear atas $CMA_t$.
                - **Musiman ($S_t$ / SI):** Fluktuasi periodik berulang tiap panjang musim $m$, dinormalisasi sehingga $\\sum SI_j = m$.
                - **Siklis ($C_t$ / CF):** Gelombang jangka menengah di sekitar garis tren ($CF_t = CMA_t / CMAT_t$, metode residu).
                - **Irregular ($I_t$):** Residu acak tak terduga dengan nilai harapan multiplikatif $I_t \\approx 1{,}0$ ($100\\%$).
                """
            ).strip()
        )
        st.caption(
            "Skala Kategori ISPU Indonesia (Permen LHK No. 14/2020): "
            "0–50 Baik | 51–100 Sedang | 101–200 Tidak Sehat | 201–300 Sangat Tidak Sehat | >300 Berbahaya."
        )

    st.subheader("Alur 6 Tahap Perhitungan Dekomposisi")
    alur_langkah = [
        ("Tahap 1", "MA & CMA", "Hitung rata-rata bergerak MA(m) lalu pusatkan menjadi CMA (berisi T × C)."),
        ("Tahap 2", "Tren (T)", "Regresi linear pada CMA dengan kode X = 0, 1, ... menghasilkan CMAT = a + bX."),
        ("Tahap 3", "Siklis (C)", "Keluarkan pengaruh tren dengan menghitung Cycle Factor: CF = CMA / CMAT."),
        ("Tahap 4", "Musiman (S)", "Hitung Rasio = Y / CMA, rata-rata per musim (CFA), dan normalisasi SI."),
        ("Tahap 5", "Irregular (I)", "Ekstrak sisa acak I = Y / (CMAT × SI × CF) untuk menilai mutu model."),
        ("Tahap 6", "Periksa I & Ramal", "Pastikan rata-rata I ≈ 1, cek SD(I), lalu ramal F = T × S × C × 1."),
    ]
    cards_html = "\n".join(
        f'<div class="flow-card"><div class="flow-num">{num_txt}</div><div class="flow-title">{title_txt}</div><div class="flow-body">{desc_txt}</div></div>'
        for num_txt, title_txt, desc_txt in alur_langkah
    )
    render_html(f'<div class="flow-grid">\n{cards_html}\n</div>')

    if is_default_jakarta:
        st.subheader("Cakupan 5 Wilayah & Stasiun Pemantau (SPKU) DKI Jakarta")
        active_kode = region_info["kode"] if region_info is not None else "ALL"
        tabel_wilayah = pd.DataFrame(
            [
                {
                    "Status": "Aktif" if r["kode"] == active_kode else "-",
                    "Kode": r["kode"],
                    "Wilayah Administrasi": r["wilayah"],
                    "Stasiun Pemantau (SPKU)": r["stasiun"],
                    "Berkas Data (2021–2025)": r["filename"],
                }
                for r in JAKARTA_REGION_DATASETS
            ]
        )
        st.dataframe(tabel_wilayah, width="stretch", hide_index=True)

        active_fname = region_info["filename"] if region_info is not None else "ispu_dki_all.csv"
        st.subheader(f"Struktur Kolom Dataset ISPU DKI Jakarta ({active_fname})")
        daftar_kolom = pd.DataFrame(
            [
                ("tanggal", "Tanggal pencatatan harian ISPU DKI Jakarta", "Tanggal (2021-01-01 s.d. 2025-02-28)"),
                ("stasiun", "Stasiun SPKU DKI Jakarta yang dipantau (DKI1–DKI5)", "Kategorikal (5 Wilayah DKI Jakarta)"),
                ("pm25", "Indeks Partikulat Halus PM2.5 (resmi mulai 2021)", "ISPU (target default)"),
                ("pm10", "Indeks Partikulat PM10", "ISPU"),
                ("so2", "Indeks Sulfur Dioksida (SO2)", "ISPU"),
                ("co", "Indeks Karbon Monoksida (CO)", "ISPU"),
                ("o3", "Indeks Ozon Permukaan (O3)", "ISPU"),
                ("no2", "Indeks Nitrogen Dioksida (NO2)", "ISPU"),
                ("max", "Nilai ISPU maksimum harian dari seluruh parameter", "ISPU"),
                ("critical", "Parameter polutan kritis dominan pada hari tersebut", "Kategorikal (PM25, PM10, O3, dll.)"),
                ("categori", "Kategori kualitas udara harian sesuai ambang ISPU", "Kategorikal (BAIK s.d. BERBAHAYA)"),
            ],
            columns=["Kolom", "Keterangan", "Satuan / Tipe"],
        )
    else:
        st.subheader("Struktur Kolom Dataset Unggahan")
        target_set = set(report.get("available_targets", []))
        kolom_sumber = report.get("original_columns") or [
            c for c in df_active.columns if c != "tanggal"
        ]
        daftar_kolom = pd.DataFrame(
            [
                (
                    col,
                    "Variabel Target (Numerik)"
                    if col in target_set
                    else "Kolom Waktu / Identitas"
                    if col.lower() in {"no", "id", "year", "month", "day", "hour", "tahun", "bulan", "hari", "jam", "tanggal", "date", "datetime", "periode"}
                    else "Kategorikal / Lainnya",
                    str(df_active[col].dtype),
                )
                for col in kolom_sumber
                if col in df_active.columns
            ],
            columns=["Kolom", "Peran Terdeteksi", "Tipe Data"],
        )

    st.dataframe(daftar_kolom, width="stretch", hide_index=True)
    st.info(
        f"Saat ini model aktif menggunakan target **{target_col}** pada agregasi **{freq} (m = {season_length})**. "
        "Pilih menu di sidebar kiri untuk melihat data, eksplorasi, dekomposisi langkah demi langkah, evaluasi, peramalan, dan ekspor."
    )


def halaman_data(
    df_active: pd.DataFrame,
    report: dict[str, Any],
    agg_df: pd.DataFrame,
    low_cov_df: pd.DataFrame,
    agg_warnings: list[str],
    target_col: str,
    freq: str,
) -> None:
    """Merender halaman Data dan Laporan Pembersihan."""
    st.header("Data dan Laporan Pembersihan")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Baris Rentang Aktif", f"{len(df_active):,}".replace(",", "."))
    m2.metric("Total Baris File CSV", f"{report['total_rows']:,}".replace(",", "."))
    m3.metric("Pemisah CSV", f"'{report['separator_detected']}'")
    m4.metric("Perbaikan Multi-Titik", f"{report['multidot_count']} nilai")

    st.subheader("Ringkasan Pembersihan Data Wajib")

    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.markdown("**a) Penanganan Nilai Kosong (`NA`)**")
        na_active = int(df_active[target_col].isna().sum()) if target_col in df_active.columns else 0
        st.write(
            f"Pada rentang aktif ({len(df_active):,} baris), kolom target `{target_col}` memiliki "
            f"**{na_active:,}** nilai kosong (`{format_angka_id(na_active / max(len(df_active), 1) * 100.0, 2)}%`). "
            "Nilai kosong **tidak diimputasi** dan barisnya **tidak dihapus** agar struktur waktu tetap utuh. "
            "Saat agregasi bulanan/harian, rata-rata dihitung menggunakan `skipna=True`."
            .replace(",", ".")
        )

        st.markdown("**c) Pembentukan Kolom Tanggal & Filter Tahun**")
        st.write(
            "Kolom `tanggal` dibentuk otomatis dari kolom waktu (`tanggal` / `date` atau `year, month, day`). "
            f"Tanggal tidak valid yang terdeteksi pada file CSV: **{report['invalid_dates_count']}** baris."
        )

    with c2:
        st.markdown("**b) Pembersihan Format Angka Multi-Titik (Ekspor Excel)**")
        if report["multidot_count"] > 0:
            st.success(
                f"Terdeteksi dan diperbaiki **{report['multidot_count']}** nilai dengan lebih dari satu tanda titik."
            )
            st.dataframe(
                report["multidot_fixes"],
                width="stretch",
                hide_index=True,
                column_config={
                    "Nilai Perbaikan": st.column_config.NumberColumn(format="%.4f")
                },
            )
        else:
            st.info(
                "Tidak ditemukan nilai angka rusak multi-titik pada berkas CSV ini "
                "(dataset memakai format desimal standar). Mekanisme perbaikan otomatis tetap aktif "
                "untuk menangani unggahan CSV dari ekspor Excel Indonesia."
            )

    st.markdown("**d) Peringatan Kelengkapan Observasi (< 70%)**")
    if agg_warnings:
        for pesan in agg_warnings:
            st.warning(pesan)
        if not low_cov_df.empty:
            tampil_low = low_cov_df[
                ["Periode", "observasi_valid", "total_observasi", "persen_valid", "Y"]
            ].rename(
                columns={
                    "observasi_valid": "Observasi Valid",
                    "total_observasi": "Total Baris",
                    "persen_valid": "Kelengkapan (%)",
                    "Y": f"Rata-rata {target_col}",
                }
            )
            st.dataframe(
                tampil_low,
                width="stretch",
                hide_index=True,
                column_config={
                    "Kelengkapan (%)": st.column_config.NumberColumn(format="%.2f%%"),
                    f"Rata-rata {target_col}": st.column_config.NumberColumn(format="%.2f"),
                },
            )
    else:
        st.success(
            f"Seluruh periode ({freq.lower()}) untuk variabel `{target_col}` pada rentang aktif memiliki kelengkapan observasi >= 70%."
        )

    st.subheader("Tabel Nilai Kosong per Kolom (Rentang Aktif)")
    kolom_asli = [c for c in report["original_columns"] if c in df_active.columns]
    na_active_tbl = pd.DataFrame(
        {
            "Kolom": kolom_asli,
            "Jumlah Kosong (Rentang Aktif)": [int(df_active[c].isna().sum()) for c in kolom_asli],
            "Persentase Kosong (%)": [
                round(float(df_active[c].isna().sum()) / max(len(df_active), 1) * 100.0, 2)
                for c in kolom_asli
            ],
        }
    )
    st.dataframe(
        na_active_tbl,
        width="stretch",
        hide_index=True,
        column_config={
            "Persentase Kosong (%)": st.column_config.NumberColumn(format="%.2f%%")
        },
    )

    st.subheader("Pratinjau Tabel Data Mentah (Rentang Aktif)")
    if len(df_active) > 100:
        col_f1, col_f2 = st.columns([1.2, 1.8])
        with col_f1:
            opsi_list = ["Awal rentang aktif", "Akhir rentang aktif"]
            if target_col in df_active.columns and df_active[target_col].isna().any():
                opsi_list.append(f"Baris dengan `{target_col}` kosong (NA)")
            if "tanggal" in df_active.columns and (
                (df_active["tanggal"] >= "2023-08-01") & (df_active["tanggal"] <= "2023-10-31")
            ).any():
                opsi_list.append("Periode Kemarau El Niño (Agt–Okt 2023)")
            opsi_tampilan = st.selectbox("Cuplikan baris yang ditampilkan", opsi_list)
        with col_f2:
            jumlah_baris = st.slider("Jumlah baris ditampilkan", 10, 200, 50, step=10)

        if opsi_tampilan.startswith("Awal"):
            df_preview = df_active.head(jumlah_baris)
        elif "kosong (NA)" in opsi_tampilan:
            df_preview = df_active[df_active[target_col].isna()].head(jumlah_baris)
        elif "El Niño" in opsi_tampilan:
            mask = (df_active["tanggal"] >= "2023-08-01") & (df_active["tanggal"] <= "2023-10-31")
            df_preview = df_active[mask].head(jumlah_baris)
        else:
            df_preview = df_active.tail(jumlah_baris)
    else:
        df_preview = df_active

    st.dataframe(df_preview, width="stretch", hide_index=True, height=340)

    with st.expander(f"Lihat ringkasan seluruh {len(agg_df)} periode hasil agregasi ({freq})"):
        st.dataframe(
            agg_df[["t", "Periode", "observasi_valid", "total_observasi", "persen_valid", "Y"]].rename(
                columns={
                    "observasi_valid": "Observasi Valid",
                    "total_observasi": "Total Baris",
                    "persen_valid": "Kelengkapan (%)",
                    "Y": f"Rata-rata {target_col}",
                }
            ),
            width="stretch",
            hide_index=True,
            column_config={
                "Kelengkapan (%)": st.column_config.NumberColumn(format="%.2f%%"),
                f"Rata-rata {target_col}": st.column_config.NumberColumn(format="%.3f"),
            },
        )


def halaman_eksplorasi(
    agg_df: pd.DataFrame,
    low_cov_df: pd.DataFrame,
    target_col: str,
    freq: str,
) -> None:
    """Merender halaman Eksplorasi Data."""
    st.header(f"Eksplorasi Deret Waktu — {target_col}")

    satuan = label_satuan(target_col)
    satuan_suffix = f" {satuan}" if satuan else ""
    y_valid = agg_df["Y"].dropna()
    if y_valid.empty:
        st.warning(f"Tidak ada nilai valid pada kolom target `{target_col}` untuk divisualisasikan.")
        return

    idx_min = y_valid.idxmin()
    idx_max = y_valid.idxmax()
    periode_min = agg_df.loc[idx_min, "Periode"]
    periode_max = agg_df.loc[idx_max, "Periode"]

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Rata-rata", f"{format_angka_id(y_valid.mean(), 2)}{satuan_suffix}")
    m2.metric("Minimum", f"{format_angka_id(y_valid.min(), 2)}{satuan_suffix}", delta=f"Periode: {periode_min}", delta_color="off")
    m3.metric("Maksimum", f"{format_angka_id(y_valid.max(), 2)}{satuan_suffix}", delta=f"Periode: {periode_max}", delta_color="off")
    m4.metric("Simpangan Baku", f"{format_angka_id(y_valid.std(ddof=1), 2)}{satuan_suffix}")

    st.markdown("")
    fig_line = go.Figure()
    fig_line.add_trace(
        go.Scatter(
            x=agg_df["tanggal_periode"],
            y=agg_df["Y"],
            mode="lines+markers" if len(agg_df) <= 120 else "lines",
            name=f"{target_col} ({freq})",
            line=dict(color=WARNA_UTAMA, width=2.2),
            marker=dict(size=5, color=WARNA_UTAMA),
            hovertemplate="%{x|%d %b %Y}<br>Nilai: %{y:.2f}<extra></extra>",
        )
    )

    if not low_cov_df.empty and freq == "Bulanan":
        fig_line.add_trace(
            go.Scatter(
                x=low_cov_df["tanggal_periode"],
                y=low_cov_df["Y"],
                mode="markers",
                name="Kelengkapan < 70%",
                marker=dict(size=10, color=WARNA_AKSEN, symbol="diamond", line=dict(width=1.5, color="#FFFFFF")),
                hovertemplate="%{x|%b %Y}<br>Nilai: %{y:.2f}<br>Catatan: Observasi < 70%<extra></extra>",
            )
        )

    fig_line.update_layout(
        title=f"Deret Waktu {target_col} Hasil Agregasi {freq}",
        xaxis_title="Periode",
        yaxis_title=f"{target_col} ({satuan})" if satuan else target_col,
    )
    st.plotly_chart(layout_plotly_dasar(fig_line, tinggi=420), width="stretch")

    col_kiri, col_kanan = st.columns(2, gap="large")
    with col_kiri:
        if freq == "Bulanan":
            urutan_musim = [NAMA_BULAN_ID[i] for i in range(1, 13)]
            x_box = agg_df["season_label"]
            judul_box = f"Sebaran Nilai {target_col} per Bulan"
        else:
            urutan_musim = [NAMA_BULAN_ID[i] for i in range(1, 13)]
            x_box = agg_df["tanggal_periode"].dt.month.map(NAMA_BULAN_ID)
            judul_box = f"Sebaran Nilai Harian {target_col} per Bulan"

        fig_box = go.Figure()
        fig_box.add_trace(
            go.Box(
                x=x_box,
                y=agg_df["Y"],
                marker_color=WARNA_SEKUNDER,
                line_color=WARNA_SEKUNDER,
                boxmean=True,
                name="Sebaran",
            )
        )
        fig_box.update_xaxes(categoryorder="array", categoryarray=urutan_musim)
        fig_box.update_layout(
            title=judul_box,
            xaxis_title="Bulan",
            yaxis_title=f"{target_col} ({satuan})" if satuan else target_col,
            showlegend=False,
        )
        st.plotly_chart(
            layout_plotly_dasar(fig_box, tinggi=390, margin_bottom=52),
            width="stretch",
        )

    with col_kanan:
        fig_hist = go.Figure()
        fig_hist.add_trace(
            go.Histogram(
                x=y_valid,
                nbinsx=20 if len(y_valid) < 150 else 35,
                marker_color=WARNA_UTAMA,
                opacity=0.85,
                name="Frekuensi",
            )
        )
        mean_val = float(y_valid.mean())
        fig_hist.add_vline(
            x=mean_val,
            line_dash="dash",
            line_color=WARNA_AKSEN,
            annotation_text=f"Rata-rata: {format_angka_id(mean_val, 2)}",
            annotation_position="top",
        )
        fig_hist.update_layout(
            title=f"Distribusi Frekuensi {target_col} ({freq})",
            xaxis_title=f"{target_col} ({satuan})" if satuan else target_col,
            yaxis_title="Jumlah Periode",
            showlegend=False,
            hovermode="closest",
        )
        st.plotly_chart(
            layout_plotly_dasar(fig_hist, tinggi=390, margin_bottom=52),
            width="stretch",
        )

    if freq == "Harian":
        with st.expander("Sebaran Nilai Harian Berdasarkan Hari dalam Seminggu (m = 7)"):
            fig_day = go.Figure()
            fig_day.add_trace(
                go.Box(
                    x=agg_df["season_label"],
                    y=agg_df["Y"],
                    marker_color=WARNA_UTAMA,
                    line_color=WARNA_UTAMA,
                    boxmean=True,
                )
            )
            fig_day.update_xaxes(
                categoryorder="array",
                categoryarray=[NAMA_HARI_ID[i] for i in range(1, 8)],
            )
            fig_day.update_layout(
                title=f"Sebaran {target_col} Harian per Hari",
                xaxis_title="Hari",
                yaxis_title=f"{target_col} ({satuan})" if satuan else target_col,
                showlegend=False,
            )
            st.plotly_chart(
                layout_plotly_dasar(fig_day, tinggi=360, margin_bottom=52),
                width="stretch",
            )


def halaman_dekomposisi(
    decomp: dict[str, Any],
    freq: str,
) -> None:
    """Merender halaman Dekomposisi langkah demi langkah, tabel akhir, grafik 4 panel, dan kesimpulan."""
    st.header("Dekomposisi Multiplikatif (Langkah demi Langkah)")

    for warn in decomp["warnings"]:
        st.warning(warn)

    tbl = decomp["table"]
    seasonal_df = decomp["seasonal_table"]
    reg = decomp["regression"]
    metrics = decomp["metrics"]
    m = decomp["season_length"]
    target_col = decomp["target_col"]

    s1, s2, s3, s4 = st.columns(4)
    s1.metric("Jumlah CMA (n_c)", f"{reg['nc']}")
    s2.metric("Intersep Tren (a)", format_angka_id(reg["a"], 3))
    s3.metric("Kemiringan Tren (b)", format_angka_id(reg["b"], 4))
    s4.metric("SD Irregular (SD(I))", format_angka_id(metrics["SD_I"], 4))

    # --- Langkah 1: MA(m) ---
    st.markdown('<div class="step-header">Langkah 1 — Rata-rata Bergerak (Moving Average, MA)</div>', unsafe_allow_html=True)
    if m % 2 == 0:
        st.write(
            f"Karena panjang musim m = {m} bernilai genap, jendela perataan sepanjang {m} periode "
            "disejajarkan di antara dua periode berurutan untuk meredam variasi musiman."
        )
        st.latex(r"MA_t = \frac{1}{m} \sum_{i = t - m/2}^{t + m/2 - 1} Y_i")
    else:
        st.write(
            f"Karena panjang musim m = {m} bernilai ganjil, rata-rata bergerak dihitung secara simetris "
            f"berpusat pada periode ke-t dengan lebar jendela {m} periode."
        )
        st.latex(r"MA_t = \frac{1}{m} \sum_{i = t - (m-1)/2}^{t + (m-1)/2} Y_i")

    df_step1 = tbl[["Periode", "t", "Y", "MA"]]
    st.dataframe(
        df_step1,
        width="stretch",
        hide_index=True,
        height=260,
        column_config={
            "Y": st.column_config.NumberColumn(format="%.3f"),
            "MA": st.column_config.NumberColumn(format="%.3f"),
        },
    )

    # --- Langkah 2: CMA ---
    st.markdown('<div class="step-header">Langkah 2 — Rata-rata Bergerak Terpusat (Centered Moving Average, CMA)</div>', unsafe_allow_html=True)
    if m % 2 == 0:
        st.write(
            f"Dua nilai MA berurutan dirata-ratakan agar sejajar tepat pada periode ke-t "
            f"(tersedia dari t = {m // 2 + 1} sampai t = {metrics['n_total'] - m // 2}, total {reg['nc']} titik)."
        )
        st.latex(r"CMA_t = \frac{MA_t + MA_{t+1}}{2}")
    else:
        st.write(
            f"Untuk panjang musim ganjil (m = {m}), nilai MA sudah tepat terpusat di periode ke-t "
            f"sehingga CMA_t = MA_t (total {reg['nc']} titik)."
        )
        st.latex(r"CMA_t = MA_t")

    df_step2 = tbl[["Periode", "t", "Y", "MA", "CMA"]]
    st.dataframe(
        df_step2,
        width="stretch",
        hide_index=True,
        height=260,
        column_config={
            "Y": st.column_config.NumberColumn(format="%.3f"),
            "MA": st.column_config.NumberColumn(format="%.3f"),
            "CMA": st.column_config.NumberColumn(format="%.3f"),
        },
    )

    # --- Langkah 3: Trend CMAT ---
    st.markdown('<div class="step-header">Langkah 3 — Komponen Tren Linear (CMAT) pada CMA</div>', unsafe_allow_html=True)
    st.write(
        "Regresi linear kuadrat terkecil dihitung terhadap nilai `CMA` dengan kode waktu `X = 0, 1, 2, ...` "
        "mulai dari baris `CMA` pertama."
    )
    st.latex(
        r"CMAT = a + bX, \qquad "
        r"b = \frac{n_c \sum (X \cdot CMA) - (\sum X)(\sum CMA)}{n_c \sum X^2 - (\sum X)^2}, \qquad "
        r"a = \frac{\sum CMA \sum X^2 - \sum X \sum (X \cdot CMA)}{n_c \sum X^2 - (\sum X)^2} = \frac{\sum CMA - b \sum X}{n_c}"
    )

    st.info(
        f"**Persamaan Garis Tren:**  `CMAT = {format_angka_id(reg['a'], 3)} + ({format_angka_id(reg['b'], 3)}) × X`  "
        f"(dengan `n_c = {reg['nc']}`)"
    )

    r1, r2, r3, r4 = st.columns(4)
    r1.metric("SUM(X)", format_angka_id(reg["sum_x"], 0))
    r2.metric("SUM(CMA)", format_angka_id(reg["sum_cma"], 3))
    r3.metric("SUM(X²)", format_angka_id(reg["sum_x2"], 0))
    r4.metric("SUM(X·CMA)", format_angka_id(reg["sum_xy"], 3))

    st.markdown("")
    reg_rows = tbl.loc[tbl["CMA"].notna(), ["Periode", "t", "CMA", "X", "X2", "XY", "CMAT"]].copy()
    reg_rows = reg_rows.rename(columns={"X2": "X^2"})
    total_row = pd.DataFrame(
        [
            {
                "Periode": "Jumlah",
                "t": None,
                "CMA": reg["sum_cma"],
                "X": reg["sum_x"],
                "X^2": reg["sum_x2"],
                "XY": reg["sum_xy"],
                "CMAT": float(reg_rows["CMAT"].sum()),
            }
        ]
    )
    reg_display = pd.concat([reg_rows, total_row], ignore_index=True)
    st.dataframe(
        reg_display,
        width="stretch",
        hide_index=True,
        height=280,
        column_config={
            "t": st.column_config.NumberColumn(format="%d"),
            "X": st.column_config.NumberColumn(format="%.0f"),
            "X^2": st.column_config.NumberColumn(format="%.0f"),
            "CMA": st.column_config.NumberColumn(format="%.3f"),
            "XY": st.column_config.NumberColumn(format="%.3f"),
            "CMAT": st.column_config.NumberColumn(format="%.3f"),
        },
    )

    # --- Langkah 4: Faktor Siklis CF ---
    st.markdown('<div class="step-header">Langkah 4 — Faktor Siklis (Cyclical Factor, CF)</div>', unsafe_allow_html=True)
    st.write(
        "Faktor siklis mengukur rasio komponen tren-siklus (`CMA`) terhadap garis tren jangka panjang (`CMAT`). "
        f"Nilai `CF` terakhir tercatat sebesar **{format_angka_id(metrics['last_CF'], 4)}**."
    )
    st.latex(r"CF_t = \frac{CMA_t}{CMAT_t}")
    df_step4 = tbl.loc[tbl["CMA"].notna(), ["Periode", "t", "CMA", "CMAT", "CF"]]
    st.dataframe(
        df_step4,
        width="stretch",
        hide_index=True,
        height=250,
        column_config={
            "CMA": st.column_config.NumberColumn(format="%.3f"),
            "CMAT": st.column_config.NumberColumn(format="%.3f"),
            "CF": st.column_config.NumberColumn(format="%.4f"),
        },
    )

    # --- Langkah 5: Rasio, CFA, dan Seasonal Index SI ---
    st.markdown('<div class="step-header">Langkah 5 — Rasio, CFA, dan Indeks Musiman (Seasonal Index, SI)</div>', unsafe_allow_html=True)
    st.write(
        "Rasio data aktual terhadap `CMA` dirata-ratakan untuk setiap indeks musim yang sama menjadi `CFA_j`, "
        f"lalu dinormalisasi menjadi Indeks Musiman `SI_j` agar berjumlah tepat m = {m}."
    )
    st.latex(
        r"\text{Rasio}_t = \frac{Y_t}{CMA_t}, \qquad "
        r"CFA_j = \overline{\text{Rasio}_j}, \qquad "
        r"SI_j = \frac{CFA_j}{\sum_{k=1}^{m} CFA_k} \times m"
    )

    col_si_tbl, col_si_chart = st.columns([1.0, 1.2], gap="large")
    with col_si_tbl:
        si_display = seasonal_df[["Musim", "Jumlah_Rasio", "CFA", "SI"]].copy()
        si_total = pd.DataFrame(
            [
                {
                    "Musim": "Total",
                    "Jumlah_Rasio": int(si_display["Jumlah_Rasio"].sum()),
                    "CFA": float(si_display["CFA"].sum()),
                    "SI": float(si_display["SI"].sum()),
                }
            ]
        )
        si_display = pd.concat([si_display, si_total], ignore_index=True)
        st.dataframe(
            si_display,
            width="stretch",
            hide_index=True,
            column_config={
                "Jumlah_Rasio": st.column_config.NumberColumn("Jumlah Rasio", format="%d"),
                "CFA": st.column_config.NumberColumn(format="%.4f"),
                "SI": st.column_config.NumberColumn(format="%.4f"),
            },
        )

    with col_si_chart:
        warna_batang = [
            WARNA_AKSEN if val >= 1.0 else WARNA_UTAMA for val in seasonal_df["SI"]
        ]
        si_min = float(seasonal_df["SI"].min())
        si_max = float(seasonal_df["SI"].max())
        y_low = 0.0 if si_min >= 0 else si_min * 1.2
        y_high = max(si_max * 1.22, 1.2)

        fig_si = go.Figure()
        fig_si.add_trace(
            go.Bar(
                x=seasonal_df["Musim"],
                y=seasonal_df["SI"],
                marker_color=warna_batang,
                text=[f"{v:.3f}" for v in seasonal_df["SI"]],
                textposition="outside",
                cliponaxis=False,
                name="Indeks Musiman (SI)",
            )
        )
        fig_si.add_hline(
            y=1.0,
            line_dash="dash",
            line_color=WARNA_NETRAL,
            annotation_text="Baseline = 1,00",
            annotation_position="top left",
        )
        fig_si.update_layout(
            title=f"Indeks Musiman (SI) — {freq}",
            xaxis_title="Musim",
            yaxis_title="SI",
            yaxis_range=[y_low, y_high],
            showlegend=False,
        )
        st.plotly_chart(
            layout_plotly_dasar(fig_si, tinggi=410, margin_top=64, margin_bottom=52),
            width="stretch",
        )

    # --- Langkah 6: Irregular I ---
    st.markdown('<div class="step-header">Langkah 6 — Komponen Acak (Irregular, I) & Pemeriksaan Sisa</div>', unsafe_allow_html=True)
    st.write(
        "Komponen acak `I` diperoleh dengan membagi data aktual `Y` oleh hasil kali komponen tren, musiman, dan siklis. "
        "Nilai harapan pada model multiplikatif adalah I ≈ 1,00 (100%) dan tidak berpola."
    )
    st.latex(
        r"I_t = \frac{Y_t}{CMAT_t \times SI_j \times CF_t} = \frac{Y_t / CMA_t}{SI_j}"
    )
    df_step6 = tbl.loc[tbl["I"].notna(), ["Periode", "t", "Y", "CMAT", "CF", "SI", "I"]]
    st.dataframe(
        df_step6,
        width="stretch",
        hide_index=True,
        height=250,
        column_config={
            "Y": st.column_config.NumberColumn(format="%.3f"),
            "CMAT": st.column_config.NumberColumn(format="%.3f"),
            "CF": st.column_config.NumberColumn(format="%.4f"),
            "SI": st.column_config.NumberColumn(format="%.4f"),
            "I": st.column_config.NumberColumn(format="%.4f"),
        },
    )

    diag_i = inspect_irregular_anomalies(decomp, top_n=5)
    st.markdown("")
    c_i1, c_i2, c_i3 = st.columns(3)
    c_i1.metric("Rata-rata Irregular (I)", format_angka_id(diag_i["mean_I"], 4), delta="Harapan ≈ 1,0000", delta_color="off")
    c_i2.metric("Simpangan Baku SD(I)", format_angka_id(diag_i["sd_I"], 4), delta="Makin kecil makin baik", delta_color="off")
    c_i3.metric("Periode Menyimpang (> 2·SD)", f"{diag_i['outlier_count']} periode")

    with st.expander("Periksa I: 5 periode dengan simpangan terbesar dari 1,00"):
        st.dataframe(
            diag_i["top_deviations"].rename(
                columns={
                    "Deviasi_Abs": "|I - 1|",
                    "Simpangan_Persen": "Simpangan dari 1 (%)",
                }
            ),
            width="stretch",
            hide_index=True,
            column_config={
                "Y": st.column_config.NumberColumn(format="%.2f"),
                "I": st.column_config.NumberColumn(format="%.4f"),
                "|I - 1|": st.column_config.NumberColumn(format="%.4f"),
                "Simpangan dari 1 (%)": st.column_config.NumberColumn(format="%.2f%%"),
            },
        )

    # --- Tabel Akhir Lengkap ---
    st.subheader("Tabel Akhir Rekapitulasi Dekomposisi")
    tabel_akhir = tbl[
        ["Periode", "t", "Y", "MA", "CMA", "X", "X2", "XY", "CMAT", "CF", "Rasio", "SI", "I"]
    ].rename(columns={"X2": "X^2"})
    st.dataframe(
        tabel_akhir,
        width="stretch",
        hide_index=True,
        height=380,
        column_config={
            "Y": st.column_config.NumberColumn(format="%.3f"),
            "MA": st.column_config.NumberColumn(format="%.3f"),
            "CMA": st.column_config.NumberColumn(format="%.3f"),
            "X": st.column_config.NumberColumn(format="%.0f"),
            "X^2": st.column_config.NumberColumn(format="%.0f"),
            "XY": st.column_config.NumberColumn(format="%.3f"),
            "CMAT": st.column_config.NumberColumn(format="%.3f"),
            "CF": st.column_config.NumberColumn(format="%.4f"),
            "Rasio": st.column_config.NumberColumn(format="%.4f"),
            "SI": st.column_config.NumberColumn(format="%.4f"),
            "I": st.column_config.NumberColumn(format="%.4f"),
        },
    )

    # --- Grafik 4 Panel ---
    st.subheader("Visualisasi 4 Komponen Dekomposisi")
    fig_4panel = make_subplots(
        rows=4,
        cols=1,
        shared_xaxes=True,
        vertical_spacing=0.085,
        subplot_titles=(
            f"1. Data Asli ({target_col})",
            "2. Komponen Tren (CMA vs Garis Tren CMAT)",
            "3. Komponen Musiman (Seasonal Index, SI)",
            "4. Komponen Acak (Irregular, I)",
        ),
    )

    fig_4panel.add_trace(
        go.Scatter(
            x=tbl["tanggal_periode"],
            y=tbl["Y"],
            mode="lines",
            name="Data Asli (Y)",
            line=dict(color=WARNA_UTAMA, width=2),
        ),
        row=1,
        col=1,
    )
    fig_4panel.add_trace(
        go.Scatter(
            x=tbl["tanggal_periode"],
            y=tbl["CMA"],
            mode="lines",
            name="CMA",
            line=dict(color=WARNA_NETRAL, width=1.6, dash="dot"),
        ),
        row=2,
        col=1,
    )
    fig_4panel.add_trace(
        go.Scatter(
            x=tbl["tanggal_periode"],
            y=tbl["T_full"],
            mode="lines",
            name="Garis Tren (CMAT)",
            line=dict(color=WARNA_AKSEN, width=2.3),
        ),
        row=2,
        col=1,
    )
    fig_4panel.add_trace(
        go.Scatter(
            x=tbl["tanggal_periode"],
            y=tbl["SI"],
            mode="lines",
            name="Indeks Musiman (SI)",
            line=dict(color=WARNA_SEKUNDER, width=2),
        ),
        row=3,
        col=1,
    )
    fig_4panel.add_trace(
        go.Scatter(
            x=tbl["tanggal_periode"],
            y=tbl["I"],
            mode="lines+markers" if len(tbl) <= 120 else "lines",
            name="Irregular (I)",
            line=dict(color="#6366F1", width=1.6),
            marker=dict(size=4),
        ),
        row=4,
        col=1,
    )
    fig_4panel.add_hline(y=1.0, line_dash="dash", line_color=WARNA_NETRAL, row=3, col=1)
    fig_4panel.add_hline(y=1.0, line_dash="dash", line_color=WARNA_NETRAL, row=4, col=1)

    layout_plotly_dasar(
        fig_4panel,
        tinggi=920,
        legend_bawah=True,
        margin_top=60,
        margin_bottom=80,
    )
    fig_4panel.update_layout(
        showlegend=True,
        legend=dict(orientation="h", yanchor="top", y=-0.05, xanchor="left", x=0),
    )
    st.plotly_chart(fig_4panel, width="stretch")

    st.subheader("Kesimpulan Otomatis Analisis Dekomposisi")
    kesimpulan = generate_decomposition_summary(decomp, freq=freq)
    render_summary_box(kesimpulan)


def halaman_evaluasi(
    decomp: dict[str, Any],
    holdout: dict[str, Any],
    freq: str,
) -> None:
    """Merender halaman Evaluasi Akurasi (In-Sample & Uji Holdout)."""
    st.header("Evaluasi Akurasi Model dan Uji Holdout")

    tbl = decomp["table"]
    metrics = decomp["metrics"]
    target_col = decomp["target_col"]
    satuan = label_satuan(target_col)

    for warn in decomp["warnings"]:
        st.warning(warn)

    st.subheader(f"Metrik Evaluasi In-Sample ({metrics['n_eval']} Periode Fitted Valid)")

    # Tata letak 3x2 agar label dan angka tidak pernah terpotong
    r1_1, r1_2, r1_3 = st.columns(3)
    r1_1.metric("MSE (Mean Squared Error)", format_angka_id(metrics["MSE"], 2))
    r1_2.metric("RMSE (Root MSE)", format_angka_id(metrics["RMSE"], 2))
    r1_3.metric("MAD (Mean Absolute Deviation)", format_angka_id(metrics["MAD"], 2))

    st.markdown("")
    r2_1, r2_2, r2_3 = st.columns(3)
    r2_1.metric("MAPE (Mean Absolute % Error)", f"{format_angka_id(metrics['MAPE'], 2)}%")
    r2_2.metric("RSFE Akhir", format_angka_id(metrics["RSFE_final"], 2))
    status_ts = "Akurat (-4 s.d. +4)" if metrics["TS_in_control_final"] else "Di Luar Batas (-4 s.d. +4)"
    r2_3.metric("Tracking Signal Akhir", format_angka_id(metrics["TS_final"], 2), delta=status_ts, delta_color="off")

    st.markdown("")
    with st.expander("Lihat rumus evaluasi kesalahan dan Tracking Signal"):
        st.latex(
            r"\hat{Y}_t = CMAT_t \times SI_j \times CF_t, \qquad e_t = Y_t - \hat{Y}_t"
        )
        st.latex(
            r"MSE = \frac{\sum e_t^2}{n}, \quad RMSE = \sqrt{MSE}, \quad "
            r"MAD = \frac{\sum |e_t|}{n}, \quad MAPE = \frac{\sum |e_t / Y_t|}{n} \times 100\%"
        )
        st.latex(
            r"RSFE_t = \sum_{k=1}^{t} e_k, \qquad "
            r"Tracking\ Signal_t = \frac{RSFE_t}{MAD} \quad (\text{batas akurat: } -4 \le TS \le +4)"
        )

    col_g1, col_g2 = st.columns(2, gap="large")
    with col_g1:
        fig_fit = go.Figure()
        fig_fit.add_trace(
            go.Scatter(
                x=tbl["tanggal_periode"],
                y=tbl["Y"],
                mode="lines",
                name="Y Aktual",
                line=dict(color=WARNA_UTAMA, width=2.2),
            )
        )
        fig_fit.add_trace(
            go.Scatter(
                x=tbl["tanggal_periode"],
                y=tbl["Fitted"],
                mode="lines",
                name="Y Ramalan (Fitted)",
                line=dict(color=WARNA_AKSEN, width=2.0, dash="dash"),
            )
        )
        fig_fit.update_layout(
            title=f"Y Aktual vs Fitted ({target_col})",
            xaxis_title="Periode",
            yaxis_title=f"{target_col} ({satuan})" if satuan else target_col,
        )
        st.plotly_chart(layout_plotly_dasar(fig_fit, tinggi=410), width="stretch")

    with col_g2:
        ts_valid = tbl.dropna(subset=["Tracking_Signal"])
        ts_min_plot = min(-4.8, float(ts_valid["Tracking_Signal"].min()) - 0.6) if not ts_valid.empty else -5.0
        ts_max_plot = max(4.8, float(ts_valid["Tracking_Signal"].max()) + 0.6) if not ts_valid.empty else 5.0

        fig_ts = go.Figure()
        fig_ts.add_hrect(
            y0=-DEFAULT_TRACKING_SIGNAL_LIMIT,
            y1=DEFAULT_TRACKING_SIGNAL_LIMIT,
            fillcolor=WARNA_ZONA_AMAN,
            line_width=0,
            annotation_text="Zona Akurat (-4 s.d. +4)",
            annotation_position="top left",
        )
        fig_ts.add_hline(y=DEFAULT_TRACKING_SIGNAL_LIMIT, line_dash="dash", line_color=WARNA_BAHAYA)
        fig_ts.add_hline(y=-DEFAULT_TRACKING_SIGNAL_LIMIT, line_dash="dash", line_color=WARNA_BAHAYA)
        fig_ts.add_hline(y=0, line_dash="dot", line_color=WARNA_NETRAL)
        fig_ts.add_trace(
            go.Scatter(
                x=ts_valid["tanggal_periode"],
                y=ts_valid["Tracking_Signal"],
                mode="lines+markers" if len(ts_valid) <= 120 else "lines",
                name="Tracking Signal",
                line=dict(color=WARNA_SEKUNDER, width=2.0),
                marker=dict(size=4),
            )
        )
        fig_ts.update_layout(
            title="Tracking Signal Sepanjang Periode Evaluasi",
            xaxis_title="Periode",
            yaxis_title="Tracking Signal (RSFE / MAD)",
            yaxis_range=[ts_min_plot, ts_max_plot],
        )
        st.plotly_chart(layout_plotly_dasar(fig_ts, tinggi=410), width="stretch")

    st.subheader("Tabel Perbandingan Y Aktual vs Y Ramalan (Fitted)")
    eval_tbl = tbl[
        ["Periode", "t", "Y", "Fitted", "Error", "Abs_Error", "Pct_Error", "RSFE", "Tracking_Signal"]
    ].rename(
        columns={
            "Y": "Y Aktual",
            "Fitted": "Y Ramalan (Fitted)",
            "Abs_Error": "|Error|",
            "Pct_Error": "APE (%)",
            "Tracking_Signal": "Tracking Signal",
        }
    )
    st.dataframe(
        eval_tbl,
        width="stretch",
        hide_index=True,
        height=320,
        column_config={
            "Y Aktual": st.column_config.NumberColumn(format="%.3f"),
            "Y Ramalan (Fitted)": st.column_config.NumberColumn(format="%.3f"),
            "Error": st.column_config.NumberColumn(format="%.3f"),
            "|Error|": st.column_config.NumberColumn(format="%.3f"),
            "APE (%)": st.column_config.NumberColumn(format="%.2f%%"),
            "RSFE": st.column_config.NumberColumn(format="%.3f"),
            "Tracking Signal": st.column_config.NumberColumn(format="%.3f"),
        },
    )

    st.markdown("---")
    st.subheader(f"Uji Validasi Out-of-Sample (Holdout {DEFAULT_HOLDOUT_PERIODS} Periode Terakhir)")

    if not holdout.get("available"):
        st.info(holdout.get("reason", "Uji holdout tidak tersedia untuk konfigurasi ini."))
    else:
        hm = holdout["metrics"]
        st.write(
            f"Model dilatih pada **{holdout['train_periods']}** periode awal ({freq.lower()}) hingga "
            f"12 periode sebelum akhir data, lalu digunakan untuk meramal **{holdout['holdout_periods']}** periode terakhir."
        )
        h1, h2, h3, h4 = st.columns(4)
        h1.metric("MSE Holdout", format_angka_id(hm["MSE"], 2))
        h2.metric("RMSE Holdout", format_angka_id(hm["RMSE"], 2))
        h3.metric("MAD Holdout", format_angka_id(hm["MAD"], 2))
        h4.metric("MAPE Holdout", f"{format_angka_id(hm['MAPE'], 2)}%")

        comp_df = holdout["comparison_df"]
        fig_holdout = go.Figure()
        fig_holdout.add_trace(
            go.Scatter(
                x=comp_df["tanggal_periode"],
                y=comp_df["Aktual"],
                mode="lines+markers",
                name="Aktual Holdout",
                line=dict(color=WARNA_UTAMA, width=2.4),
            )
        )
        fig_holdout.add_trace(
            go.Scatter(
                x=comp_df["tanggal_periode"],
                y=comp_df["Ramalan_Holdout"],
                mode="lines+markers",
                name="Ramalan Holdout",
                line=dict(color=WARNA_AKSEN, width=2.2, dash="dash"),
            )
        )
        fig_holdout.update_layout(
            title="Aktual vs Ramalan pada 12 Periode Holdout",
            xaxis_title="Periode",
            yaxis_title=f"{target_col} ({satuan})" if satuan else target_col,
        )
        st.plotly_chart(layout_plotly_dasar(fig_holdout, tinggi=390), width="stretch")

        st.dataframe(
            comp_df.drop(columns=["tanggal_periode"]).rename(
                columns={
                    "Ramalan_Holdout": "Ramalan",
                    "Abs_Error": "|Error|",
                    "Pct_Error": "APE (%)",
                }
            ),
            width="stretch",
            hide_index=True,
            column_config={
                "Aktual": st.column_config.NumberColumn(format="%.2f"),
                "Ramalan": st.column_config.NumberColumn(format="%.2f"),
                "Error": st.column_config.NumberColumn(format="%.2f"),
                "|Error|": st.column_config.NumberColumn(format="%.2f"),
                "APE (%)": st.column_config.NumberColumn(format="%.2f%%"),
            },
        )


def halaman_peramalan(
    decomp: dict[str, Any],
    forecast_df: pd.DataFrame,
    freq: str,
    cyclic_mode: str,
    df_full: pd.DataFrame | None = None,
) -> None:
    """Merender halaman Peramalan ke Depan beserta pita rentang wajar dan kesimpulan."""
    st.header("Peramalan Periode Mendatang")

    tbl = decomp["table"]
    metrics = decomp["metrics"]
    target_col = decomp["target_col"]
    satuan = label_satuan(target_col)
    satuan_suffix = f" {satuan}" if satuan else ""
    is_ispu = target_col in NUMERIC_COLUMNS_JAKARTA

    for warn in decomp["warnings"]:
        st.warning(warn)

    first = forecast_df.iloc[0]
    kategori_html = (
        f"<br>Kategori ISPU: <strong>{klasifikasi_ispu(first['Ramalan'])}</strong>"
        if is_ispu
        else ""
    )

    col_hero, col_komponen = st.columns([1.05, 1.25], gap="large")
    with col_hero:
        render_html(
            f"""
            <div class="hero-forecast">
                <div class="hero-label">Ramalan 1 Periode ke Depan • {first['Periode']}</div>
                <div class="hero-value">{format_angka_id(first['Ramalan'], 2)}{satuan_suffix}</div>
                <div class="hero-sub">
                    Rentang wajar F × (1 ± 2·SD(I)):<br>
                    <strong>{format_angka_id(first['Batas_Bawah'], 2)}</strong>
                    s.d. <strong>{format_angka_id(first['Batas_Atas'], 2)}</strong>{satuan_suffix}{kategori_html}
                </div>
            </div>
            """
        )

    with col_komponen:
        # Grid 2x2 agar tidak sempit dan tidak terpotong
        row_k1_1, row_k1_2 = st.columns(2)
        row_k1_1.metric("Komponen Tren (T)", format_angka_id(first["T"], 2))
        row_k1_2.metric("Indeks Musiman (SI)", format_angka_id(first["SI"], 3))
        st.markdown("")
        row_k2_1, row_k2_2 = st.columns(2)
        row_k2_1.metric("Faktor Siklis (C)", format_angka_id(first["C"], 4))
        row_k2_2.metric("Simpangan Acak SD(I)", format_angka_id(metrics["SD_I"], 4))

    with st.expander("Rumus Peramalan dan Pita Rentang Wajar"):
        st.latex(
            r"F_{t} = T_t \times S_t \times C_t \times 1, \qquad "
            r"T_t = a + b \cdot X_{t}, \quad X_t = t - \left(\lfloor m/2 \rfloor + 1\right)"
        )
        st.latex(
            r"\text{Rentang Wajar} = F_t \times \left(1 \pm 2 \times SD(I)\right)"
        )

    opsi_riwayat = st.radio(
        "Rentang data historis pada grafik",
        ["Tampilkan seluruh riwayat", "Tampilkan 36 periode terakhir"]
        if len(tbl) > 48
        else ["Tampilkan seluruh riwayat"],
        horizontal=True,
    )
    hist_plot = tbl.tail(36) if "36" in opsi_riwayat else tbl

    x_f = forecast_df["tanggal_periode"].tolist()
    y_f = forecast_df["Ramalan"].tolist()
    y_upper = forecast_df["Batas_Atas"].tolist()
    y_lower = forecast_df["Batas_Bawah"].tolist()

    fig_fc = go.Figure()
    fig_fc.add_trace(
        go.Scatter(
            x=x_f + x_f[::-1],
            y=y_upper + y_lower[::-1],
            fill="toself",
            fillcolor=WARNA_PITA,
            line=dict(color="rgba(255,255,255,0)"),
            hoverinfo="skip",
            name="Pita Rentang Wajar (± 2·SD(I))",
        )
    )
    fig_fc.add_trace(
        go.Scatter(
            x=hist_plot["tanggal_periode"],
            y=hist_plot["Y"],
            mode="lines",
            name="Data Aktual (Y)",
            line=dict(color=WARNA_UTAMA, width=2.2),
        )
    )
    fig_fc.add_trace(
        go.Scatter(
            x=[hist_plot["tanggal_periode"].iloc[-1]] + x_f,
            y=[hist_plot["Y"].iloc[-1]] + y_f,
            mode="lines+markers",
            name=f"Ramalan ({cyclic_mode})",
            line=dict(color=WARNA_AKSEN, width=2.6, dash="dash"),
            marker=dict(size=6, color=WARNA_AKSEN),
        )
    )
    fig_fc.update_layout(
        title=f"Proyeksi {len(forecast_df)} Periode ke Depan — {target_col} ({freq})",
        xaxis_title="Periode",
        yaxis_title=f"{target_col} ({satuan})" if satuan else target_col,
    )
    st.plotly_chart(layout_plotly_dasar(fig_fc, tinggi=460), width="stretch")

    st.subheader("Tabel Hasil Peramalan Lengkap")
    tampil_fc = forecast_df[
        ["Periode", "t", "X", "Musim", "T", "SI", "C", "Ramalan", "Batas_Bawah", "Batas_Atas"]
    ].rename(
        columns={
            "Batas_Bawah": "Batas Bawah",
            "Batas_Atas": "Batas Atas",
        }
    )
    if is_ispu:
        tampil_fc["Kategori ISPU"] = tampil_fc["Ramalan"].map(klasifikasi_ispu)
    st.dataframe(
        tampil_fc,
        width="stretch",
        hide_index=True,
        column_config={
            "T": st.column_config.NumberColumn(format="%.3f"),
            "SI": st.column_config.NumberColumn(format="%.4f"),
            "C": st.column_config.NumberColumn(format="%.4f"),
            "Ramalan": st.column_config.NumberColumn(format="%.2f"),
            "Batas Bawah": st.column_config.NumberColumn(format="%.2f"),
            "Batas Atas": st.column_config.NumberColumn(format="%.2f"),
        },
    )

    # Tampilkan validasi aktual jika file CSV memiliki data melampaui akhir rentang latih (mis. Jan–Feb 2025)
    if df_full is not None and freq == "Bulanan" and target_col in df_full.columns:
        max_hist_dt = pd.to_datetime(tbl["tanggal_periode"].max())
        df_after = df_full[df_full["tanggal"] > (max_hist_dt + pd.offsets.MonthEnd(0))].copy()
        if not df_after.empty:
            df_after["tanggal_periode"] = df_after["tanggal"].dt.to_period("M").dt.to_timestamp()
            act_after = df_after.groupby("tanggal_periode", as_index=False)[target_col].mean()
            merged_val = forecast_df.merge(act_after, on="tanggal_periode", how="inner")
            if not merged_val.empty:
                merged_val["Aktual"] = merged_val[target_col]
                merged_val["Selisih (Y-F)"] = merged_val["Aktual"] - merged_val["Ramalan"]
                merged_val["APE (%)"] = (
                    (merged_val["Selisih (Y-F)"].abs() / merged_val["Aktual"].abs()) * 100.0
                )
                merged_val["Status Rentang"] = merged_val.apply(
                    lambda r: "Dalam Rentang Wajar"
                    if r["Batas_Bawah"] <= r["Aktual"] <= r["Batas_Atas"]
                    else "Di Luar Rentang",
                    axis=1,
                )
                st.subheader("Validasi Terhadap Data Aktual Tersedia di Dataset")
                st.dataframe(
                    merged_val[
                        ["Periode", "Aktual", "Ramalan", "Batas_Bawah", "Batas_Atas", "Selisih (Y-F)", "APE (%)", "Status Rentang"]
                    ].rename(columns={"Batas_Bawah": "Batas Bawah", "Batas_Atas": "Batas Atas"}),
                    width="stretch",
                    hide_index=True,
                    column_config={
                        "Aktual": st.column_config.NumberColumn(format="%.2f"),
                        "Ramalan": st.column_config.NumberColumn(format="%.2f"),
                        "Batas Bawah": st.column_config.NumberColumn(format="%.2f"),
                        "Batas Atas": st.column_config.NumberColumn(format="%.2f"),
                        "Selisih (Y-F)": st.column_config.NumberColumn(format="%.2f"),
                        "APE (%)": st.column_config.NumberColumn(format="%.2f%%"),
                    },
                )

    st.subheader("Kesimpulan Otomatis Peramalan")
    kesimpulan_fc = generate_forecast_summary(decomp, forecast_df, cyclic_mode=cyclic_mode)
    render_summary_box(kesimpulan_fc)


def halaman_unduh(
    decomp: dict[str, Any],
    forecast_df: pd.DataFrame,
    holdout: dict[str, Any],
    report: dict[str, Any],
    freq: str,
    cyclic_mode: str,
    region_label: str | None = None,
    region_slug: str = "dki_jakarta",
) -> None:
    """Merender halaman Unduh untuk mengekspor hasil ke Excel dan CSV."""
    st.header("Unduh Hasil Perhitungan dan Peramalan")
    st.write(
        "Ekspor seluruh tabel langkah dekomposisi, indeks musiman, evaluasi akurasi, "
        "uji holdout, dan hasil peramalan ke format Excel multi-sheet (`.xlsx`) atau CSV."
    )

    target_slug = decomp["target_col"].replace(".", "")
    freq_slug = freq.lower()

    excel_bytes = buat_excel_tercache(
        decomp_result=decomp,
        forecast_df=forecast_df,
        holdout_result=holdout,
        cleaning_report=report,
        freq=freq,
        cyclic_mode=cyclic_mode,
        region_label=region_label,
        schema_version=CACHE_SCHEMA_VERSION,
    )

    tbl = decomp["table"]
    df_dekomposisi = tbl[
        ["Periode", "t", "Y", "MA", "CMA", "X", "X2", "XY", "CMAT", "CF", "Rasio", "SI", "I"]
    ].rename(columns={"X2": "X^2"})
    df_evaluasi = tbl[
        ["Periode", "t", "Y", "Fitted", "Error", "Abs_Error", "Pct_Error", "RSFE", "Tracking_Signal"]
    ]
    df_ramalan = forecast_df[
        ["Periode", "t", "X", "Musim", "T", "SI", "C", "Ramalan", "Batas_Bawah", "Batas_Atas"]
    ]

    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.subheader("Berkas Excel Lengkap (.xlsx)")
        st.write(
            "Mencakup lembar kerja `Ringkasan`, `Tabel Dekomposisi`, `Indeks Musiman`, "
            "`Evaluasi Fitted`, `Peramalan`, serta `Uji Holdout`, `Laporan Nilai Kosong`, dan `Perbaikan Multi-Titik` "
            "bila tersedia. Seluruh nilai hitung memakai **rumus Excel standar** (`=AVERAGE`, `=SUM`, `=AVERAGEIF`, `=VLOOKUP`, `=STDEV`, `=SQRT`) "
            "yang rapi dan mudah diperiksa."
        )
        st.caption(
            "Contoh rumus di Excel: `MA =AVERAGE(C2:C13)`, `CMA =(D8+D9)/2`, "
            "`CF =E8/I8`, `Rasio =C8/E8`, `I =C8/(I8*L8*J8)` (tanpa `IF`/`ISNUMBER`)."
        )
        st.download_button(
            label="Unduh Laporan Excel Lengkap (.xlsx)",
            data=excel_bytes,
            file_name=f"dekomposisi_ispu_{region_slug}_{target_slug}_{freq_slug}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
        )
        if st.button("Bersihkan Cache & Buat Ulang File Excel", width="stretch"):
            st.cache_data.clear()
            st.rerun()

    with c2:
        st.subheader("Berkas CSV Terpisah (.csv)")
        st.download_button(
            label="Unduh CSV Tabel Dekomposisi (Langkah 1–6)",
            data=df_dekomposisi.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"tabel_dekomposisi_{region_slug}_{target_slug}_{freq_slug}.csv",
            mime="text/csv",
            width="stretch",
        )
        st.download_button(
            label="Unduh CSV Hasil Peramalan",
            data=df_ramalan.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"hasil_peramalan_{region_slug}_{target_slug}_{freq_slug}.csv",
            mime="text/csv",
            width="stretch",
        )
        st.download_button(
            label="Unduh CSV Evaluasi Fitted & Tracking Signal",
            data=df_evaluasi.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"evaluasi_fitted_{region_slug}_{target_slug}_{freq_slug}.csv",
            mime="text/csv",
            width="stretch",
        )

    st.subheader("Pratinjau Data Siap Unduh (Peramalan)")
    st.dataframe(df_ramalan, width="stretch", hide_index=True)


def main() -> None:
    """Titik masuk utama aplikasi Streamlit."""
    terapkan_gaya_antarmuka()

    with st.sidebar:
        st.markdown("### Navigasi")
        halaman_aktif = st.radio(
            "Pilih Halaman",
            DAFTAR_HALAMAN,
            label_visibility="collapsed",
        )

        st.markdown("---")
        st.markdown("### Pengaturan")

        uploaded_file = st.file_uploader(
            "Unggah CSV sendiri (opsional)",
            type=["csv"],
            help="Kosongkan untuk memakai dataset bawaan ISPU DKI Jakarta (2021–2025, 5 wilayah/stasiun SPKU). "
            "Mendukung pemisah (;) atau (,), kolom tanggal tunggal maupun (year, month, day), "
            "dan pilihan variabel target otomatis menyesuaikan kolom numerik pada CSV.",
        )

        selected_region_info: dict[str, str] | None = None
        if uploaded_file is None:
            region_by_label = {r["label"]: r for r in JAKARTA_REGION_DATASETS}
            selected_region_label = st.selectbox(
                "Wilayah / Daerah DKI Jakarta",
                options=list(region_by_label.keys()),
                index=0,
                key="jakarta_region_select",
                help=(
                    "Persempit lingkup analisis ke salah satu dari 5 wilayah kota administrasi DKI Jakarta "
                    "(DKI1–DKI5) atau pilih gabungan seluruh DKI Jakarta."
                ),
            )
            selected_region_info = region_by_label[selected_region_label]
            if selected_region_info["kode"] != "ALL":
                st.caption(
                    f"SPKU aktif: **{selected_region_info['stasiun']}** ({selected_region_info['wilayah']}). "
                    "Catatan: data tahun 2022 tidak tercatat pada berkas stasiun terpisah dari Kaggle; "
                    "agregasi otomatis melewati bulan kosong (`skipna=True`)."
                )

    # Muat & bersihkan data (dari unggahan pengguna atau dataset wilayah DKI Jakarta)
    is_default_jakarta = uploaded_file is None
    try:
        if uploaded_file is not None:
            file_bytes = uploaded_file.getvalue()
            df_clean, report = muat_dataset_unggulan(file_bytes)
            sumber_label = f"Unggahan: {uploaded_file.name}"
            region_slug = "kustom"
        else:
            assert selected_region_info is not None
            active_data_path = DATA_DIR / selected_region_info["filename"]
            if not active_data_path.exists():
                st.error(
                    f"Berkas dataset wilayah tidak ditemukan di `{active_data_path}`. "
                    f"Pastikan berkas `data/{selected_region_info['filename']}` tersedia atau unggah berkas CSV melalui sidebar."
                )
                return
            mtime = active_data_path.stat().st_mtime
            df_clean, report = muat_dataset_default(str(active_data_path), mtime)
            sumber_label = selected_region_info["label"]
            region_slug = selected_region_info["slug"]
    except Exception as exc:
        st.error(f"Gagal memuat dataset: {exc}")
        return

    pilihan_target: list[str] = report.get("available_targets", [])
    if not pilihan_target:
        st.error("Tidak ditemukan kolom numerik yang dapat dipilih sebagai variabel target.")
        return
    default_idx = (
        pilihan_target.index("pm25")
        if "pm25" in pilihan_target
        else pilihan_target.index("pm2.5")
        if "pm2.5" in pilihan_target
        else 0
    )

    years_avail: list[int] = report.get("years_available", [])
    year_range: tuple[int, int] | None = None

    with st.sidebar:
        target_col = st.selectbox(
            "Variabel Target",
            options=pilihan_target,
            index=default_idx,
            key=f"target_select_{sumber_label}_{'_'.join(pilihan_target)}",
            format_func=lambda c: f"{c} — {DESKRIPSI_VARIABEL[c]}" if c in DESKRIPSI_VARIABEL else c,
        )

        if len(years_avail) >= 2:
            y_min, y_max = years_avail[0], years_avail[-1]
            if is_default_jakarta:
                y_min = max(y_min, DEFAULT_FILTER_START_YEAR)
                default_years = (
                    DEFAULT_FILTER_START_YEAR,
                    min(DEFAULT_FILTER_END_YEAR, y_max),
                )
                slider_key = "year_range_jakarta_2021_plus"
            else:
                default_years = (y_min, y_max)
                slider_key = f"year_range_{sumber_label}"
            year_range = st.slider(
                "Rentang Tahun Analisis",
                min_value=y_min,
                max_value=y_max,
                value=default_years,
                step=1,
                key=slider_key,
                help="Dataset ISPU DKI Jakarta ditetapkan mulai 2021 (default: 2021–2024 = 48 bulan penuh; data 2025 tersedia hingga Februari untuk validasi).",
            )

        freq = st.radio(
            "Frekuensi Agregasi",
            options=["Bulanan", "Harian"],
            index=0,
            format_func=lambda f: f"{f} (m = {SEASON_LENGTH_BY_FREQ[f]})",
        )

        horizon = st.slider(
            "Horizon Peramalan (periode)",
            min_value=1,
            max_value=12,
            value=12,
            step=1,
        )

        cyclic_mode = st.radio(
            "Faktor Siklis Peramalan (C)",
            options=["C = 1", "Nilai C terakhir"],
            index=0,
            help="Gunakan C = 1 untuk proyeksi siklis netral atau gunakan nilai CF terakhir yang teramati.",
        )

        st.markdown("---")
        st.caption("Metode: Dekomposisi Multiplikatif (Y = T × S × C × I)")

    season_length = SEASON_LENGTH_BY_FREQ[freq]

    try:
        df_active = (
            filter_by_year_range(df_clean, year_range[0], year_range[1])
            if year_range is not None
            else df_clean
        )
        agg_df, low_cov_df, agg_warnings = hitung_agregasi_tercache(
            df_active,
            target_col=target_col,
            freq=freq,
            valid_threshold=DEFAULT_VALID_RATIO_THRESHOLD,
        )
    except Exception as exc:
        st.error(f"Gagal melakukan agregasi data: {exc}")
        return

    rentang_tahun_label = f"{year_range[0]}–{year_range[1]}" if year_range is not None else ""
    tampilkan_bilah_konteks(
        sumber_label=sumber_label,
        target_col=target_col,
        freq=freq,
        season_length=season_length,
        horizon=horizon,
        cyclic_mode=cyclic_mode,
        n_periode=len(agg_df),
        rentang_tahun_label=rentang_tahun_label,
    )

    if halaman_aktif == "Beranda":
        halaman_beranda(
            df_active,
            report,
            agg_df,
            target_col,
            freq,
            season_length,
            is_default_jakarta=is_default_jakarta,
            year_range=year_range,
            region_info=selected_region_info,
        )
        return

    if halaman_aktif == "Data":
        halaman_data(df_active, report, agg_df, low_cov_df, agg_warnings, target_col, freq)
        return

    if halaman_aktif == "Eksplorasi":
        halaman_eksplorasi(agg_df, low_cov_df, target_col, freq)
        return

    try:
        decomp = hitung_dekomposisi_tercache(
            agg_df,
            season_length=season_length,
            target_col=target_col,
            ts_limit=DEFAULT_TRACKING_SIGNAL_LIMIT,
        )
        forecast_df = forecast_decomposition(
            decomp,
            horizon=horizon,
            cyclic_mode=cyclic_mode,
            freq=freq,
        )
        holdout = hitung_holdout_tercache(
            agg_df,
            season_length=season_length,
            holdout_periods=DEFAULT_HOLDOUT_PERIODS,
            cyclic_mode=cyclic_mode,
            freq=freq,
            target_col=target_col,
        )
    except Exception as exc:
        st.error(f"Perhitungan dekomposisi tidak dapat dijalankan: {exc}")
        return

    if halaman_aktif == "Dekomposisi":
        halaman_dekomposisi(decomp, freq)
    elif halaman_aktif == "Evaluasi":
        halaman_evaluasi(decomp, holdout, freq)
    elif halaman_aktif == "Peramalan":
        halaman_peramalan(decomp, forecast_df, freq, cyclic_mode, df_full=df_clean)
    elif halaman_aktif == "Unduh":
        halaman_unduh(
            decomp,
            forecast_df,
            holdout,
            report,
            freq,
            cyclic_mode,
            region_label=sumber_label,
            region_slug=region_slug,
        )


if __name__ == "__main__":
    main()
