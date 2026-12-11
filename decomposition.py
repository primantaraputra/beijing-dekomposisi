"""Modul perhitungan murni untuk peramalan metode dekomposisi multiplikatif.

Modul ini tidak bergantung pada Streamlit sehingga dapat diuji secara terpisah
dengan pytest maupun digunakan kembali pada berbagai antarmuka. Seluruh rumus
dekomposisi klasik (Y = T x S x C x I) diimplementasikan dari nol menggunakan
NumPy dan Pandas.
"""

from __future__ import annotations

import io
from pathlib import Path
import re
from typing import Any, BinaryIO, Union

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd

# Konstanta konfigurasi default (dapat ditimpa lewat parameter fungsi)
DEFAULT_TARGET_COLUMNS: tuple[str, ...] = (
    "pm25",
    "pm10",
    "so2",
    "co",
    "o3",
    "no2",
    "max",
    "pm2.5",
    "TEMP",
    "PRES",
    "DEWP",
    "Iws",
)
NUMERIC_COLUMNS_JAKARTA: tuple[str, ...] = (
    "pm25",
    "pm10",
    "so2",
    "co",
    "o3",
    "no2",
    "max",
)
NUMERIC_COLUMNS_KNOWN: tuple[str, ...] = (
    "No",
    "year",
    "month",
    "day",
    "hour",
    "pm2.5",
    "DEWP",
    "TEMP",
    "PRES",
    "Iws",
    "Is",
    "Ir",
) + NUMERIC_COLUMNS_JAKARTA
REQUIRED_TIME_COLUMNS: tuple[str, ...] = ("year", "month", "day")
DEFAULT_PLAUSIBLE_RANGES: dict[str, tuple[float, float]] = {
    "pm25": (0.0, 1000.0),
    "pm10": (0.0, 1000.0),
    "so2": (0.0, 1000.0),
    "co": (0.0, 1000.0),
    "o3": (0.0, 1000.0),
    "no2": (0.0, 1000.0),
    "max": (0.0, 1000.0),
    "TEMP": (-45.0, 45.0),
    "PRES": (950.0, 1100.0),
    "DEWP": (-50.0, 45.0),
    "pm2.5": (0.0, 2000.0),
    "Iws": (0.0, 2000.0),
    "Is": (0.0, 500.0),
    "Ir": (0.0, 500.0),
}
DEFAULT_VALID_RATIO_THRESHOLD: float = 0.70
DEFAULT_TRACKING_SIGNAL_LIMIT: float = 4.0
DEFAULT_HOLDOUT_PERIODS: int = 12
DEFAULT_FILTER_START_YEAR: int = 2021
DEFAULT_FILTER_END_YEAR: int = 2024

JAKARTA_REGION_DATASETS: tuple[dict[str, str], ...] = (
    {
        "label": "Semua Wilayah DKI Jakarta (Gabungan 5 SPKU)",
        "kode": "ALL",
        "wilayah": "Seluruh DKI Jakarta (5 Wilayah)",
        "stasiun": "Gabungan 5 SPKU (Nilai Tertinggi Harian)",
        "filename": "ispu_dki_all.csv",
        "slug": "dki_jakarta_semua",
    },
    {
        "label": "Jakarta Pusat — DKI1 (Bundaran HI)",
        "kode": "DKI1",
        "wilayah": "Jakarta Pusat",
        "stasiun": "DKI1 (Bundaran HI)",
        "filename": "ispu_dki1.csv",
        "slug": "dki1_jakarta_pusat",
    },
    {
        "label": "Jakarta Utara — DKI2 (Kelapa Gading)",
        "kode": "DKI2",
        "wilayah": "Jakarta Utara",
        "stasiun": "DKI2 (Kelapa Gading)",
        "filename": "ispu_dki2.csv",
        "slug": "dki2_jakarta_utara",
    },
    {
        "label": "Jakarta Selatan — DKI3 (Jagakarsa)",
        "kode": "DKI3",
        "wilayah": "Jakarta Selatan",
        "stasiun": "DKI3 (Jagakarsa)",
        "filename": "ispu_dki3.csv",
        "slug": "dki3_jakarta_selatan",
    },
    {
        "label": "Jakarta Timur — DKI4 (Lubang Buaya)",
        "kode": "DKI4",
        "wilayah": "Jakarta Timur",
        "stasiun": "DKI4 (Lubang Buaya)",
        "filename": "ispu_dki4.csv",
        "slug": "dki4_jakarta_timur",
    },
    {
        "label": "Jakarta Barat — DKI5 (Kebon Jeruk)",
        "kode": "DKI5",
        "wilayah": "Jakarta Barat",
        "stasiun": "DKI5 (Kebon Jeruk)",
        "filename": "ispu_dki5.csv",
        "slug": "dki5_jakarta_barat",
    },
)

NAMA_BULAN_ID: dict[int, str] = {
    1: "Jan",
    2: "Feb",
    3: "Mar",
    4: "Apr",
    5: "Mei",
    6: "Jun",
    7: "Jul",
    8: "Agu",
    9: "Sep",
    10: "Okt",
    11: "Nov",
    12: "Des",
}

NAMA_BULAN_PANJANG_ID: dict[int, str] = {
    1: "Januari",
    2: "Februari",
    3: "Maret",
    4: "April",
    5: "Mei",
    6: "Juni",
    7: "Juli",
    8: "Agustus",
    9: "September",
    10: "Oktober",
    11: "November",
    12: "Desember",
}

NAMA_HARI_ID: dict[int, str] = {
    1: "Senin",
    2: "Selasa",
    3: "Rabu",
    4: "Kamis",
    5: "Jumat",
    6: "Sabtu",
    7: "Minggu",
}

SEASON_LENGTH_BY_FREQ: dict[str, int] = {
    "Bulanan": 12,
    "Harian": 7,
}


def format_angka_id(nilai: float | int | None, desimal: int = 2) -> str:
    """Memformat angka ke format desimal Indonesia (pemisah ribuan titik, desimal koma)."""
    if nilai is None or (isinstance(nilai, float) and not np.isfinite(nilai)):
        return "-"
    terformat = f"{float(nilai):,.{desimal}f}"
    # Tukar pemisah ribuan dan desimal ala konvensi Indonesia
    return terformat.replace(",", "X").replace(".", ",").replace("X", ".")


def klasifikasi_ispu(nilai: float | int | None) -> str:
    """Mengklasifikasikan nilai ISPU sesuai Permen LHK No. 14 Tahun 2020."""
    if nilai is None or (isinstance(nilai, float) and not np.isfinite(nilai)):
        return "-"
    v = float(nilai)
    if v <= 50.0:
        return "Baik"
    if v <= 100.0:
        return "Sedang"
    if v <= 200.0:
        return "Tidak Sehat"
    if v <= 300.0:
        return "Sangat Tidak Sehat"
    return "Berbahaya"


def filter_by_year_range(
    df_clean: pd.DataFrame,
    start_year: int | None = None,
    end_year: int | None = None,
) -> pd.DataFrame:
    """Memfilter DataFrame hasil pembersihan berdasarkan rentang tahun inklusif."""
    if "tanggal" not in df_clean.columns:
        raise ValueError("Kolom 'tanggal' belum tersedia. Jalankan load_and_clean_data dahulu.")
    df_sub = df_clean[df_clean["tanggal"].notna()].copy()
    years = df_sub["tanggal"].dt.year
    mask = pd.Series(True, index=df_sub.index)
    if start_year is not None:
        mask &= years >= int(start_year)
    if end_year is not None:
        mask &= years <= int(end_year)
    filtered = df_sub.loc[mask].sort_values("tanggal", kind="mergesort").reset_index(drop=True)
    if filtered.empty:
        raise ValueError(
            f"Tidak ada data pada rentang tahun {start_year}–{end_year}. Pilih rentang tahun lain."
        )
    return filtered


def _read_first_line(source: Union[str, Path, bytes, BinaryIO]) -> str:
    """Membaca baris pertama dari path, bytes, atau buffer tanpa mengubah posisi akhir."""
    if isinstance(source, (str, Path)):
        path_obj = Path(source)
        if not path_obj.exists():
            raise FileNotFoundError(
                f"Berkas dataset tidak ditemukan di lokasi: {path_obj}"
            )
        if path_obj.is_dir():
            raise IsADirectoryError(
                f"Lokasi yang diberikan adalah direktori, bukan berkas CSV: {path_obj}"
            )
        with path_obj.open("rb") as fh:
            raw_line = fh.readline()
        return raw_line.decode("utf-8-sig", errors="replace")

    if isinstance(source, bytes):
        first_nl = source.find(b"\n")
        raw_line = source[:first_nl] if first_nl != -1 else source
        return raw_line.decode("utf-8-sig", errors="replace")

    pos = source.tell() if hasattr(source, "tell") else None
    raw_line = source.readline()
    if pos is not None and hasattr(source, "seek"):
        source.seek(pos)
    if isinstance(raw_line, bytes):
        return raw_line.decode("utf-8-sig", errors="replace")
    return str(raw_line)


def detect_csv_separator(
    source: Union[str, Path, bytes, BinaryIO], default_sep: str = ";"
) -> str:
    """Mendeteksi pemisah kolom CSV (titik koma atau koma) dari baris header."""
    header = _read_first_line(source)
    semicolon_count = header.count(";")
    comma_count = header.count(",")
    if semicolon_count == 0 and comma_count == 0:
        return default_sep
    return ";" if semicolon_count >= comma_count else ","


def _repair_multidot_value(
    raw_str: str,
    min_val: float | None = None,
    max_val: float | None = None,
    max_power: int = 24,
) -> tuple[float, bool]:
    """Memperbaiki string angka dengan lebih dari satu titik akibat format Excel.

    Untuk kolom dengan rentang wajar (`min_val`, `max_val`), seluruh tanda titik
    dihilangkan lalu angka diskalakan dengan 10^k hingga masuk ke rentang wajar.
    Untuk kolom kustom tanpa rentang wajar, pola pemisah ribuan Indonesia
    (mis. `1.250.000` atau `1.250.000,50`) dikonversi langsung ke float.
    """
    stripped = raw_str.strip()
    cleaned = stripped.replace(".", "").replace(",", ".")
    try:
        numeric_val = float(cleaned)
    except ValueError:
        return np.nan, False

    if min_val is None or max_val is None:
        # Terima angka multi-titik bertipe ribuan Indonesia untuk kolom kustom
        if re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+(?:,\d+)?", stripped):
            return float(numeric_val), True
        return np.nan, False

    if numeric_val == 0.0:
        if min_val <= 0.0 <= max_val:
            return 0.0, True
        return np.nan, False

    for power in range(max_power + 1):
        scaled = numeric_val / (10.0**power)
        if min_val <= scaled <= max_val:
            return float(scaled), True
        if min_val > 0.0 and abs(scaled) < min_val:
            break
        if abs(scaled) < 1e-12:
            break

    return np.nan, False


def _convert_series_to_numeric(
    series: pd.Series,
    col_name: str,
    no_series: pd.Series | None,
    plausible_ranges: dict[str, tuple[float, float]],
) -> tuple[pd.Series, list[dict[str, Any]]]:
    """Mengonversi kolom string menjadi numerik serta memperbaiki nilai multi-titik."""
    fixes: list[dict[str, Any]] = []
    values_str = series.astype("string").str.strip()
    non_null_mask = series.notna() & values_str.ne("")

    # Deteksi nilai dengan lebih dari satu titik (contoh: 1.466.666.667)
    multidot_mask = non_null_mask & (values_str.str.count(r"\.") > 1)
    # Normalisasi desimal koma tunggal (contoh: 14,67 -> 14.67) jika tidak ada titik
    single_comma_mask = (
        non_null_mask
        & ~multidot_mask
        & (values_str.str.count(",") == 1)
        & (values_str.str.count(r"\.") == 0)
    )

    prepared = series.copy()
    if single_comma_mask.any():
        prepared.loc[single_comma_mask] = (
            values_str.loc[single_comma_mask].str.replace(",", ".", regex=False)
        )

    bounds = plausible_ranges.get(col_name)
    min_val, max_val = bounds if bounds is not None else (None, None)

    if multidot_mask.any():
        for idx in series.index[multidot_mask]:
            raw_val = str(series.loc[idx]).strip()
            repaired_val, ok = _repair_multidot_value(
                raw_val, min_val=min_val, max_val=max_val
            )
            prepared.loc[idx] = repaired_val if ok else np.nan
            row_no = no_series.loc[idx] if no_series is not None else idx + 1
            fixes.append(
                {
                    "No": str(row_no),
                    "Kolom": col_name,
                    "Nilai Asli": raw_val,
                    "Nilai Perbaikan": repaired_val if ok else np.nan,
                    "Status": "Diperbaiki" if ok else "Gagal -> NaN",
                }
            )

    numeric_series = pd.to_numeric(prepared, errors="coerce")
    return numeric_series, fixes


def _resolve_time_columns(df_clean: pd.DataFrame) -> tuple[pd.Series, set[str]]:
    """Membentuk seri datetime `tanggal` secara fleksibel dari format kolom waktu umum.

    Mendukung:
    1. Kolom terpisah `year`, `month`, `day` (opsional `hour`) atau padanan Indonesia (`tahun`, `bulan`, `hari`, `jam`).
    2. Data bulanan berkolom `year`, `month` (atau `tahun`, `bulan`) tanpa kolom hari.
    3. Kolom tanggal tunggal (`tanggal`, `tgl`, `date`, `datetime`, `timestamp`, `waktu`, `periode`).
    """
    col_map = {col.lower(): col for col in df_clean.columns}
    time_cols_used: set[str] = set()

    y_col = col_map.get("year") or col_map.get("tahun")
    m_col = col_map.get("month") or col_map.get("bulan")
    d_col = col_map.get("day") or col_map.get("hari")
    h_col = col_map.get("hour") or col_map.get("jam")

    if y_col and m_col:
        time_cols_used.update({y_col, m_col})
        years = pd.to_numeric(df_clean[y_col], errors="coerce")
        months = pd.to_numeric(df_clean[m_col], errors="coerce")
        if d_col:
            time_cols_used.add(d_col)
            days = pd.to_numeric(df_clean[d_col], errors="coerce")
        else:
            days = pd.Series(1, index=df_clean.index)
        if h_col:
            time_cols_used.add(h_col)
            hours = pd.to_numeric(df_clean[h_col], errors="coerce").fillna(0)
        else:
            hours = pd.Series(0, index=df_clean.index)

        df_clean["year"] = years
        df_clean["month"] = months
        df_clean["day"] = days
        if h_col:
            df_clean["hour"] = pd.to_numeric(df_clean[h_col], errors="coerce")

        tanggal = pd.to_datetime(
            pd.DataFrame({"year": years, "month": months, "day": days, "hour": hours}),
            errors="coerce",
        )
        return tanggal, time_cols_used

    date_aliases = ("tanggal", "tgl", "date", "datetime", "timestamp", "waktu", "periode")
    found_date_col = next((col_map[a] for a in date_aliases if a in col_map), None)
    if found_date_col:
        time_cols_used.add(found_date_col)
        raw_dt = df_clean[found_date_col].astype("string").str.strip()
        # Deteksi format dd/mm/yyyy atau dd-mm-yyyy (mis. 15/03/2020)
        slash_parts = raw_dt.dropna().str.extract(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})")
        prefer_dayfirst = False
        if not slash_parts.empty and slash_parts[0].notna().any():
            first_nums = pd.to_numeric(slash_parts[0], errors="coerce")
            if (first_nums > 12).any():
                prefer_dayfirst = True

        if prefer_dayfirst:
            tanggal = pd.to_datetime(raw_dt, errors="coerce", dayfirst=True, format="mixed")
        else:
            tanggal = pd.to_datetime(raw_dt, errors="coerce", format="mixed")
            if tanggal.notna().sum() < max(1, len(raw_dt) // 2):
                tanggal_dayfirst = pd.to_datetime(raw_dt, errors="coerce", dayfirst=True, format="mixed")
                if tanggal_dayfirst.notna().sum() > tanggal.notna().sum():
                    tanggal = tanggal_dayfirst

        df_clean["year"] = tanggal.dt.year
        df_clean["month"] = tanggal.dt.month
        df_clean["day"] = tanggal.dt.day
        df_clean["hour"] = tanggal.dt.hour
        return tanggal, time_cols_used

    raise ValueError(
        "Kolom waktu wajib tidak ditemukan pada dataset. "
        "Sediakan kolom (year, month, day), atau (year, month), atau satu kolom tanggal "
        "bernama tanggal / date / datetime / periode."
    )


def load_and_clean_data(
    source: Union[str, Path, bytes, BinaryIO],
    plausible_ranges: dict[str, tuple[float, float]] | None = None,
    na_values: tuple[str, ...] = ("NA", "na", "NaN", "", "-", "---", "TIDAK ADA DATA"),
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Membaca dataset CSV dengan dtype=str lalu membersihkan dan mengonversi ke numerik.

    Parameter
    ---------
    source : str | Path | bytes | BinaryIO
        Lokasi berkas CSV atau objek bytes/file-like dari unggahan pengguna.
    plausible_ranges : dict, optional
        Peta rentang wajar (min, max) untuk penskalaan ulang nilai multi-titik.
    na_values : tuple[str, ...]
        Daftar representasi nilai kosong pada berkas sumber.

    Mengembalikan
    -------------
    tuple[pd.DataFrame, dict[str, Any]]
        DataFrame terstruktur lengkap dengan kolom `tanggal` beserta kamus laporan
        pembersihan data.
    """
    ranges = dict(DEFAULT_PLAUSIBLE_RANGES)
    if plausible_ranges:
        ranges.update(plausible_ranges)

    try:
        sep = detect_csv_separator(source)
        if isinstance(source, bytes):
            read_target: Any = io.BytesIO(source)
        else:
            if hasattr(source, "seek"):
                source.seek(0)
            read_target = source

        df_raw = pd.read_csv(
            read_target,
            sep=sep,
            na_values=list(na_values),
            dtype=str,
            keep_default_na=True,
        )
    except (FileNotFoundError, IsADirectoryError):
        raise
    except UnicodeDecodeError as exc:
        raise ValueError(
            "Berkas CSV gagal dibaca karena encoding karakter tidak didukung "
            "(gunakan UTF-8)."
        ) from exc
    except pd.errors.EmptyDataError as exc:
        raise ValueError("Berkas CSV kosong dan tidak memiliki baris data.") from exc
    except pd.errors.ParserError as exc:
        raise ValueError(
            "Format berkas CSV tidak valid atau pemisah kolom tidak konsisten."
        ) from exc
    except Exception as exc:
        raise ValueError(f"Gagal membaca berkas CSV: {exc}") from exc

    if df_raw.empty:
        raise ValueError("Dataset tidak memiliki baris observasi untuk diproses.")

    # Rapikan spasi pada nama kolom jika ada
    df_raw.columns = [str(col).strip() for col in df_raw.columns]
    original_cols = list(df_raw.columns)

    # Catat ringkasan nilai kosong sebelum konversi
    missing_before = df_raw.isna().sum()

    df_clean = df_raw.copy()
    tanggal_series, time_cols_used = _resolve_time_columns(df_clean)
    df_clean["tanggal"] = tanggal_series
    invalid_dates_count = int(df_clean["tanggal"].isna().sum())

    if df_clean["tanggal"].notna().sum() == 0:
        raise ValueError(
            "Seluruh nilai tanggal gagal dibentuk. Periksa format tanggal atau kolom waktu Anda."
        )

    no_col = next((c for c in original_cols if c.lower() == "no"), None)
    no_series = df_raw[no_col] if no_col else None
    all_fixes: list[dict[str, Any]] = []

    excluded_target_lower = {
        "no", "id", "index", "year", "month", "day", "hour",
        "tahun", "bulan", "hari", "jam",
        "tanggal", "tgl", "date", "datetime", "timestamp", "waktu", "periode",
        "cbwd", "is", "ir",
        "stasiun", "station", "critical", "categori", "kategori",
    }
    categorical_lower = {
        "cbwd", "tanggal", "tgl", "date", "datetime", "timestamp", "waktu", "periode",
        "stasiun", "station", "critical", "categori", "kategori",
    } | {c.lower() for c in time_cols_used if c.lower() not in {"year", "month", "day", "hour", "tahun", "bulan", "hari", "jam"}}

    numeric_candidates: list[str] = []
    fallback_numeric: list[str] = []

    for col in original_cols:
        col_low = col.lower()
        if col_low in categorical_lower:
            continue
        converted, col_fixes = _convert_series_to_numeric(
            df_clean[col],
            col_name=col,
            no_series=no_series,
            plausible_ranges=ranges,
        )
        is_known_num = col in NUMERIC_COLUMNS_KNOWN
        valid_ratio = converted.notna().sum() / max(df_clean[col].notna().sum(), 1)
        if is_known_num or valid_ratio >= 0.5:
            df_clean[col] = converted
            all_fixes.extend(col_fixes)
            if col_low not in excluded_target_lower:
                numeric_candidates.append(col)
            elif col_low in {"is", "ir"}:
                fallback_numeric.append(col)

    # Urutkan secara kronologis sambil menjaga indeks bersih
    df_clean = df_clean.sort_values("tanggal", kind="mergesort").reset_index(drop=True)

    # Susun urutan pilihan target secara dinamis menyesuaikan kolom CSV
    prioritized_targets = [
        col for col in DEFAULT_TARGET_COLUMNS if col in df_clean.columns and col in numeric_candidates
    ]
    extra_targets = [
        col for col in numeric_candidates if col not in prioritized_targets
    ]
    available_targets = prioritized_targets + extra_targets
    if not available_targets:
        available_targets = fallback_numeric
    if not available_targets:
        raise ValueError(
            "Tidak ditemukan kolom numerik yang dapat dijadikan variabel target pada berkas CSV."
        )

    missing_after = df_clean[original_cols].isna().sum()
    missing_summary = pd.DataFrame(
        {
            "Kolom": original_cols,
            "Kosong Awal": [int(missing_before[c]) for c in original_cols],
            "Kosong Setelah Pembersihan": [int(missing_after[c]) for c in original_cols],
            "Persentase Kosong (%)": [
                round(float(missing_after[c]) / len(df_clean) * 100.0, 2)
                for c in original_cols
            ],
        }
    )

    multidot_df = (
        pd.DataFrame(all_fixes)
        if all_fixes
        else pd.DataFrame(
            columns=["No", "Kolom", "Nilai Asli", "Nilai Perbaikan", "Status"]
        )
    )

    valid_years = sorted(
        int(y) for y in df_clean["tanggal"].dt.year.dropna().unique().tolist()
    )
    stations_available = (
        sorted(df_clean["stasiun"].dropna().astype(str).unique().tolist())
        if "stasiun" in df_clean.columns
        else []
    )
    pm25_col_found = (
        "pm25"
        if "pm25" in df_clean.columns
        else "pm2.5"
        if "pm2.5" in df_clean.columns
        else None
    )

    cleaning_report: dict[str, Any] = {
        "total_rows": int(len(df_clean)),
        "total_cols": int(len(original_cols)),
        "original_columns": original_cols,
        "separator_detected": sep,
        "date_min": df_clean["tanggal"].min(),
        "date_max": df_clean["tanggal"].max(),
        "years_available": valid_years,
        "stations_available": stations_available,
        "missing_summary": missing_summary,
        "multidot_fixes": multidot_df,
        "multidot_count": int(len(multidot_df)),
        "invalid_dates_count": invalid_dates_count,
        "pm25_col": pm25_col_found,
        "pm25_na_count": int(df_clean[pm25_col_found].isna().sum())
        if pm25_col_found is not None
        else 0,
        "available_targets": available_targets,
    }

    return df_clean, cleaning_report


def aggregate_time_series(
    df_clean: pd.DataFrame,
    target_col: str,
    freq: str = "Bulanan",
    valid_threshold: float = DEFAULT_VALID_RATIO_THRESHOLD,
) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """Mengagregasi data per jam menjadi deret waktu bulanan atau harian.

    Nilai kosong (NaN) diabaikan saat menghitung rata-rata (skipna=True).
    Periode dengan rasio observasi valid di bawah `valid_threshold` ditandai
    sebagai peringatan kelengkapan data.
    """
    if target_col not in df_clean.columns:
        raise ValueError(f"Variabel target '{target_col}' tidak ditemukan dalam dataset.")
    if freq not in SEASON_LENGTH_BY_FREQ:
        raise ValueError(
            f"Frekuensi '{freq}' tidak valid. Pilih 'Bulanan' atau 'Harian'."
        )
    if "tanggal" not in df_clean.columns:
        raise ValueError("Kolom 'tanggal' belum tersedia. Jalankan load_and_clean_data dahulu.")

    df_valid_dt = df_clean[df_clean["tanggal"].notna()].copy()
    if df_valid_dt.empty:
        raise ValueError("Tidak ada baris dengan tanggal yang valid untuk diagregasi.")

    if freq == "Bulanan":
        df_valid_dt["tanggal_periode"] = (
            df_valid_dt["tanggal"].dt.to_period("M").dt.to_timestamp()
        )
        grouped = (
            df_valid_dt.groupby("tanggal_periode", as_index=False)[target_col]
            .agg(
                observasi_valid="count",
                total_observasi="size",
                Y="mean",
            )
            .sort_values("tanggal_periode")
            .reset_index(drop=True)
        )
        # Pastikan deret waktu bulanan kontinu tanpa bulan terlewat
        full_range = pd.date_range(
            grouped["tanggal_periode"].min(),
            grouped["tanggal_periode"].max(),
            freq="MS",
        )
        grouped = (
            pd.DataFrame({"tanggal_periode": full_range})
            .merge(grouped, on="tanggal_periode", how="left")
        )
        grouped["observasi_valid"] = grouped["observasi_valid"].fillna(0).astype(int)
        grouped["total_observasi"] = grouped["total_observasi"].fillna(0).astype(int)
        grouped["season_idx"] = grouped["tanggal_periode"].dt.month.astype(int)
        grouped["season_label"] = grouped["season_idx"].map(NAMA_BULAN_ID)
        grouped["Periode"] = grouped.apply(
            lambda r: f"{NAMA_BULAN_ID[int(r['season_idx'])]} {r['tanggal_periode'].year}",
            axis=1,
        )
    else:
        df_valid_dt["tanggal_periode"] = df_valid_dt["tanggal"].dt.floor("D")
        grouped = (
            df_valid_dt.groupby("tanggal_periode", as_index=False)[target_col]
            .agg(
                observasi_valid="count",
                total_observasi="size",
                Y="mean",
            )
            .sort_values("tanggal_periode")
            .reset_index(drop=True)
        )
        full_range = pd.date_range(
            grouped["tanggal_periode"].min(),
            grouped["tanggal_periode"].max(),
            freq="D",
        )
        grouped = (
            pd.DataFrame({"tanggal_periode": full_range})
            .merge(grouped, on="tanggal_periode", how="left")
        )
        grouped["observasi_valid"] = grouped["observasi_valid"].fillna(0).astype(int)
        grouped["total_observasi"] = grouped["total_observasi"].fillna(0).astype(int)
        grouped["season_idx"] = (grouped["tanggal_periode"].dt.dayofweek + 1).astype(int)
        grouped["season_label"] = grouped["season_idx"].map(NAMA_HARI_ID)
        grouped["Periode"] = grouped["tanggal_periode"].dt.strftime("%Y-%m-%d")

    grouped["persen_valid"] = np.where(
        grouped["total_observasi"] > 0,
        grouped["observasi_valid"] / grouped["total_observasi"] * 100.0,
        0.0,
    )
    grouped["t"] = np.arange(1, len(grouped) + 1, dtype=int)

    threshold_pct = valid_threshold * 100.0
    low_cov = grouped[grouped["persen_valid"] < threshold_pct].copy()

    warnings_list: list[str] = []
    if not low_cov.empty:
        if freq == "Bulanan":
            med_obs = float(grouped["total_observasi"].median()) if not grouped.empty else 0.0
            satuan_obs = "hari" if med_obs <= 31 else "jam" if med_obs >= 200 else "observasi"
            daftar_bulan = ", ".join(
                f"{r['Periode']} ({int(r['observasi_valid'])}/{int(r['total_observasi'])} {satuan_obs} = {format_angka_id(r['persen_valid'], 1)}%)"
                for _, r in low_cov.head(8).iterrows()
            )
            extra = f" (+{len(low_cov) - 8} bulan lainnya)" if len(low_cov) > 8 else ""
            warnings_list.append(
                f"Terdapat {len(low_cov)} bulan dengan observasi valid {target_col} di bawah {int(threshold_pct)}%: {daftar_bulan}{extra}."
            )
        else:
            warnings_list.append(
                f"Terdapat {len(low_cov)} hari dengan observasi valid {target_col} di bawah {int(threshold_pct)}% "
                f"(termasuk {int((grouped['observasi_valid'] == 0).sum())} hari tanpa data sama sekali)."
            )

    # Peringatan jika rentang kalender kurang dari 2 tahun
    span_days = (
        grouped["tanggal_periode"].max() - grouped["tanggal_periode"].min()
    ).days + 1
    if span_days < 730:
        warnings_list.append(
            f"Rentang waktu dataset hanya {span_days} hari (kurang dari 2 tahun penuh)."
        )

    return grouped, low_cov, warnings_list


def _safe_divide(numerator: np.ndarray, denominator: np.ndarray) -> np.ndarray:
    """Membagi dua array NumPy secara aman tanpa ZeroDivisionError."""
    num = np.asarray(numerator, dtype=float)
    den = np.asarray(denominator, dtype=float)
    out = np.full(np.broadcast_shapes(num.shape, den.shape), np.nan, dtype=float)
    valid = np.isfinite(num) & np.isfinite(den) & ~np.isclose(den, 0.0, atol=1e-12)
    out[valid] = num[valid] / den[valid]
    return out


def decompose_multiplicative(
    agg_df: pd.DataFrame,
    season_length: int,
    target_col: str = "pm25",
    tracking_signal_limit: float = DEFAULT_TRACKING_SIGNAL_LIMIT,
) -> dict[str, Any]:
    """Melakukan dekomposisi deret waktu multiplikatif (Y = T x S x C x I) dari nol.

    Rumus mengikuti metode klasik:
    1. MA(m) sepanjang jendela m periode
    2. CMA (rata-rata dua MA berurutan untuk m genap; sama dengan MA untuk m ganjil)
    3. Regresi linear CMAT = a + b*X pada nilai CMA valid (X = 0, 1, 2, ...)
    4. Faktor siklis CF = CMA / CMAT
    5. Rasio = Y / CMA, CFA_j = rata-rata Rasio musim j, SI_j = CFA_j / sum(CFA) * m
    6. Komponen acak I = Y / (CMAT * SI * CF), Fitted = CMAT * SI * CF
    """
    if season_length < 2:
        raise ValueError("Panjang musim (m) harus minimal 2 periode.")

    if "Y" not in agg_df.columns or "season_idx" not in agg_df.columns:
        raise ValueError("Data agregasi harus memiliki kolom 'Y' dan 'season_idx'.")

    df = agg_df.copy().reset_index(drop=True)
    n = len(df)
    m = int(season_length)
    min_required = 2 * m

    if n < min_required:
        if m == 12:
            raise ValueError(
                f"Data kurang dari 2 tahun: hanya tersedia {n} periode bulanan. "
                f"Dibutuhkan minimal {min_required} periode (2 tahun / 24 bulan) "
                "untuk menghitung dekomposisi musiman."
            )
        raise ValueError(
            f"Data tidak mencukupi untuk dekomposisi (tersedia {n} periode, "
            f"minimal {min_required} periode untuk panjang musim m={m})."
        )

    y = pd.to_numeric(df["Y"], errors="coerce").to_numpy(dtype=float)
    valid_y = y[np.isfinite(y)]
    if len(valid_y) < min_required:
        raise ValueError(
            f"Jumlah periode dengan nilai {target_col} valid ({len(valid_y)}) "
            f"kurang dari batas minimal {min_required} periode."
        )

    t_arr = np.arange(1, n + 1, dtype=int)
    half = m // 2

    # Langkah 1: Moving Average MA(m)
    ma = np.full(n, np.nan, dtype=float)
    if m % 2 == 0:
        # Untuk m genap, MA_t = rata-rata Y_(t-m/2)..Y_(t+m/2-1) pada t = m/2+1 .. n-m/2+1
        for idx in range(half, n - half + 1):
            window = y[idx - half : idx + half]
            if int(np.sum(np.isfinite(window))) >= half:
                ma[idx] = float(np.nanmean(window))
    else:
        # Untuk m ganjil, MA terpusat di idx: jendela [idx-half .. idx+half]
        for idx in range(half, n - half):
            window = y[idx - half : idx + half + 1]
            if np.any(np.isfinite(window)):
                ma[idx] = float(np.nanmean(window))

    # Langkah 2: Centered Moving Average CMA
    cma = np.full(n, np.nan, dtype=float)
    if m % 2 == 0:
        for idx in range(half, n - half):
            if np.isfinite(ma[idx]) and np.isfinite(ma[idx + 1]):
                cma[idx] = 0.5 * (ma[idx] + ma[idx + 1])
    else:
        cma[:] = ma

    # Langkah 3: Regresi Linear Tren pada CMA
    valid_cma_mask = np.isfinite(cma)
    nc = int(np.sum(valid_cma_mask))
    if nc < 2:
        raise ValueError(
            "Nilai CMA yang valid kurang dari 2 titik sehingga garis tren tidak dapat dihitung."
        )

    x_col = np.full(n, np.nan, dtype=float)
    # Kode X mulai dari 0 pada slot CMA pertama (t = half + 1 -> idx = half)
    x_col[valid_cma_mask] = (np.where(valid_cma_mask)[0] - half).astype(float)

    x_valid = x_col[valid_cma_mask]
    cma_valid = cma[valid_cma_mask]

    sum_x = float(np.sum(x_valid))
    sum_cma = float(np.sum(cma_valid))
    sum_x2 = float(np.sum(x_valid**2))
    sum_xy = float(np.sum(x_valid * cma_valid))

    denom_reg = nc * sum_x2 - (sum_x**2)
    if np.isclose(denom_reg, 0.0):
        raise ValueError("Variasi indeks waktu X bernilai nol; regresi tren gagal dihitung.")

    b = (nc * sum_xy - sum_x * sum_cma) / denom_reg
    a = (sum_cma - b * sum_x) / nc

    x2_col = np.where(valid_cma_mask, x_col**2, np.nan)
    xy_col = np.where(valid_cma_mask, x_col * cma, np.nan)
    cmat = np.where(valid_cma_mask, a + b * x_col, np.nan)
    t_full = a + b * (t_arr - (half + 1))

    # Langkah 4: Faktor Siklis CF = CMA / CMAT
    cf = _safe_divide(cma, cmat)
    valid_cf = cf[np.isfinite(cf)]
    if len(valid_cf) == 0:
        raise ValueError(
            "Faktor siklis (CF) tidak dapat dihitung karena seluruh CMAT bernilai nol atau NaN."
        )
    last_cf = float(valid_cf[-1])

    # Langkah 5: Rasio, CFA, dan Seasonal Index SI
    rasio = _safe_divide(y, cma)
    season_series = df["season_idx"].astype(int)
    rasio_series = pd.Series(rasio, index=df.index)

    cfa_rows: list[dict[str, Any]] = []
    for j in range(1, m + 1):
        mask_j = season_series == j
        vals_j = rasio_series.loc[mask_j].dropna()
        cfa_val = float(vals_j.mean()) if not vals_j.empty else np.nan
        nama_musim = (
            NAMA_BULAN_ID.get(j, f"Musim {j}")
            if m == 12
            else NAMA_HARI_ID.get(j, f"Musim {j}")
            if m == 7
            else f"Musim {j}"
        )
        cfa_rows.append(
            {
                "season_idx": j,
                "Musim": nama_musim,
                "Jumlah_Rasio": int(len(vals_j)),
                "CFA": cfa_val,
            }
        )

    seasonal_df = pd.DataFrame(cfa_rows)
    if seasonal_df["CFA"].isna().any():
        missing_seasons = ", ".join(
            seasonal_df.loc[seasonal_df["CFA"].isna(), "Musim"].tolist()
        )
        raise ValueError(
            f"Indeks musiman gagal dihitung karena musim berikut tidak memiliki rasio valid: {missing_seasons}."
        )

    cfa_sum = float(seasonal_df["CFA"].sum())
    if np.isclose(cfa_sum, 0.0):
        raise ValueError(
            "Total rata-rata rasio musiman (SUM CFA) bernilai nol sehingga indeks musiman (SI) tidak terdefinisi."
        )

    seasonal_df["SI"] = seasonal_df["CFA"] / cfa_sum * float(m)
    si_map = dict(zip(seasonal_df["season_idx"], seasonal_df["SI"]))
    si_col = season_series.map(si_map).to_numpy(dtype=float)

    # Langkah 6: Irregular I dan Fitted
    expected_without_i = cmat * si_col * cf
    irregular = _safe_divide(y, expected_without_i)
    valid_i = irregular[np.isfinite(irregular)]
    sd_i = float(np.std(valid_i, ddof=1)) if len(valid_i) > 1 else 0.0

    fitted = cmat * si_col * cf
    error = y - fitted
    abs_error = np.abs(error)
    pct_error = _safe_divide(abs_error, np.abs(y)) * 100.0

    eval_mask = np.isfinite(y) & np.isfinite(fitted)
    if not np.any(eval_mask):
        raise ValueError("Tidak ada periode valid untuk menghitung evaluasi error.")

    e_eval = error[eval_mask]
    y_eval = y[eval_mask]
    n_eval = int(len(e_eval))

    mse = float(np.mean(e_eval**2))
    rmse = float(np.sqrt(mse))
    mad = float(np.mean(np.abs(e_eval)))

    nonzero_eval = ~np.isclose(y_eval, 0.0, atol=1e-12)
    mape = (
        float(np.mean(np.abs(e_eval[nonzero_eval]) / np.abs(y_eval[nonzero_eval])) * 100.0)
        if np.any(nonzero_eval)
        else np.nan
    )

    rsfe_col = np.full(n, np.nan, dtype=float)
    rsfe_vals = np.cumsum(e_eval)
    rsfe_col[eval_mask] = rsfe_vals

    ts_col = np.full(n, np.nan, dtype=float)
    if not np.isclose(mad, 0.0):
        ts_vals = rsfe_vals / mad
        ts_col[eval_mask] = ts_vals
        ts_final = float(ts_vals[-1])
        ts_min = float(np.min(ts_vals))
        ts_max = float(np.max(ts_vals))
        in_control_mask = np.abs(ts_vals) <= tracking_signal_limit
        ts_in_control_final = bool(abs(ts_final) <= tracking_signal_limit)
        ts_pct_in_control = float(np.mean(in_control_mask) * 100.0)
    else:
        ts_final = np.nan
        ts_min = np.nan
        ts_max = np.nan
        ts_in_control_final = True
        ts_pct_in_control = 100.0

    # Peringatan metodologis jika data memiliki nilai <= 0
    model_warnings: list[str] = []
    if np.any(valid_y <= 0.0):
        model_warnings.append(
            f"Variabel '{target_col}' memiliki nilai nol atau negatif (min = {format_angka_id(float(np.min(valid_y)), 2)}). "
            "Pada metode dekomposisi multiplikatif (Y = T x S x C x I), nilai nol/negatif dapat membuat rasio "
            "Y/CMA, indeks musiman (SI), dan MAPE menjadi tidak stabil atau bertanda negatif."
        )
    if not ts_in_control_final:
        model_warnings.append(
            f"Tracking signal akhir ({format_angka_id(ts_final, 2)}) berada di luar batas kendali "
            f"-{int(tracking_signal_limit)} s.d. +{int(tracking_signal_limit)}."
        )

    result_table = pd.DataFrame(
        {
            "Periode": df["Periode"] if "Periode" in df.columns else t_arr.astype(str),
            "tanggal_periode": df["tanggal_periode"]
            if "tanggal_periode" in df.columns
            else pd.NaT,
            "season_idx": season_series,
            "season_label": df["season_label"]
            if "season_label" in df.columns
            else season_series.astype(str),
            "t": t_arr,
            "Y": y,
            "MA": ma,
            "CMA": cma,
            "X": x_col,
            "X2": x2_col,
            "XY": xy_col,
            "CMAT": cmat,
            "T_full": t_full,
            "CF": cf,
            "Rasio": rasio,
            "SI": si_col,
            "I": irregular,
            "Fitted": fitted,
            "Error": error,
            "Abs_Error": abs_error,
            "Pct_Error": pct_error,
            "RSFE": rsfe_col,
            "Tracking_Signal": ts_col,
        }
    )

    return {
        "target_col": target_col,
        "season_length": m,
        "table": result_table,
        "seasonal_table": seasonal_df,
        "si_map": si_map,
        "regression": {
            "a": float(a),
            "b": float(b),
            "nc": nc,
            "sum_x": sum_x,
            "sum_cma": sum_cma,
            "sum_x2": sum_x2,
            "sum_xy": sum_xy,
        },
        "metrics": {
            "n_total": n,
            "n_eval": n_eval,
            "MSE": mse,
            "RMSE": rmse,
            "MAD": mad,
            "MAPE": mape,
            "RSFE_final": float(rsfe_vals[-1]),
            "TS_final": ts_final,
            "TS_min": ts_min,
            "TS_max": ts_max,
            "TS_in_control_final": ts_in_control_final,
            "TS_pct_in_control": ts_pct_in_control,
            "SD_I": sd_i,
            "last_CF": last_cf,
        },
        "warnings": model_warnings,
    }


def inspect_irregular_anomalies(
    decomp_result: dict[str, Any], top_n: int = 5
) -> dict[str, Any]:
    """Memeriksa rata-rata komponen acak I (~1,0) dan mengidentifikasi periode
    dengan penyimpangan terbesar dari 1,0 (sesuai langkah Periksa I pada materi kuliah).
    """
    tbl = decomp_result["table"]
    valid_i_df = tbl.loc[tbl["I"].notna(), ["Periode", "t", "Y", "I"]].copy()
    if valid_i_df.empty:
        return {
            "mean_I": np.nan,
            "sd_I": np.nan,
            "outlier_count": 0,
            "top_deviations": pd.DataFrame(
                columns=["Periode", "t", "Y", "I", "Deviasi_Abs", "Simpangan_Persen", "Keterangan"]
            ),
        }

    mean_i = float(valid_i_df["I"].mean())
    sd_i = float(decomp_result["metrics"]["SD_I"])
    threshold = 2.0 * sd_i

    valid_i_df["Deviasi_Abs"] = (valid_i_df["I"] - 1.0).abs()
    valid_i_df["Simpangan_Persen"] = (valid_i_df["I"] - 1.0) * 100.0
    valid_i_df["Keterangan"] = np.where(
        valid_i_df["Deviasi_Abs"] > threshold,
        "Menyimpang Jauh (> 2·SD)",
        "Dalam Batas Wajar",
    )

    outlier_count = int((valid_i_df["Deviasi_Abs"] > threshold).sum())
    top_df = (
        valid_i_df.sort_values("Deviasi_Abs", ascending=False)
        .head(int(top_n))
        .reset_index(drop=True)
    )
    return {
        "mean_I": mean_i,
        "sd_I": sd_i,
        "outlier_count": outlier_count,
        "top_deviations": top_df,
    }


def forecast_decomposition(
    decomp_result: dict[str, Any],
    horizon: int = 12,
    cyclic_mode: str = "C = 1",
    freq: str = "Bulanan",
) -> pd.DataFrame:
    """Menghitung peramalan ke depan F = T x S x C x 1 beserta rentang wajar F x (1 +/- 2 x SD(I))."""
    if horizon < 1:
        raise ValueError("Horizon peramalan harus minimal 1 periode.")

    table = decomp_result["table"]
    reg = decomp_result["regression"]
    metrics = decomp_result["metrics"]
    si_map: dict[int, float] = decomp_result["si_map"]
    m = int(decomp_result["season_length"])

    a = float(reg["a"])
    b = float(reg["b"])
    n_total = int(metrics["n_total"])
    sd_i = float(metrics["SD_I"])
    half = m // 2

    use_last_c = "terakhir" in cyclic_mode.lower()
    c_val = float(metrics["last_CF"]) if use_last_c else 1.0

    last_date = pd.to_datetime(table["tanggal_periode"].iloc[-1])

    rows: list[dict[str, Any]] = []
    for step in range(1, int(horizon) + 1):
        t_future = n_total + step
        x_future = t_future - (half + 1)
        trend_val = a + b * x_future

        if freq == "Bulanan":
            future_date = last_date + pd.DateOffset(months=step)
            season_idx = int(future_date.month)
            periode_label = f"{NAMA_BULAN_ID[season_idx]} {future_date.year}"
            musim_label = NAMA_BULAN_PANJANG_ID[season_idx]
        else:
            future_date = last_date + pd.Timedelta(days=step)
            season_idx = int(future_date.dayofweek + 1)
            periode_label = future_date.strftime("%Y-%m-%d")
            musim_label = NAMA_HARI_ID[season_idx]

        s_val = float(si_map[season_idx])
        forecast_val = trend_val * s_val * c_val * 1.0
        bound_1 = forecast_val * (1.0 - 2.0 * sd_i)
        bound_2 = forecast_val * (1.0 + 2.0 * sd_i)

        rows.append(
            {
                "Periode": periode_label,
                "tanggal_periode": future_date,
                "t": int(t_future),
                "X": int(x_future),
                "season_idx": season_idx,
                "Musim": musim_label,
                "T": float(trend_val),
                "SI": s_val,
                "C": c_val,
                "Ramalan": float(forecast_val),
                "Batas_Bawah": float(min(bound_1, bound_2)),
                "Batas_Atas": float(max(bound_1, bound_2)),
            }
        )

    return pd.DataFrame(rows)


def evaluate_holdout(
    agg_df: pd.DataFrame,
    season_length: int,
    holdout_periods: int = DEFAULT_HOLDOUT_PERIODS,
    cyclic_mode: str = "C = 1",
    freq: str = "Bulanan",
    target_col: str = "pm25",
) -> dict[str, Any]:
    """Melakukan uji holdout: melatih model hingga `holdout_periods` sebelum akhir data
    lalu mengevaluasi ramalan pada `holdout_periods` periode terakhir.
    """
    n_total = len(agg_df)
    min_train = 2 * int(season_length)
    if n_total < min_train + holdout_periods:
        return {
            "available": False,
            "reason": (
                f"Uji holdout {holdout_periods} periode membutuhkan minimal "
                f"{min_train + holdout_periods} periode data (tersedia {n_total} periode)."
            ),
        }

    train_df = agg_df.iloc[:-holdout_periods].reset_index(drop=True)
    test_df = agg_df.iloc[-holdout_periods:].reset_index(drop=True)

    try:
        train_result = decompose_multiplicative(
            train_df,
            season_length=season_length,
            target_col=target_col,
        )
        holdout_forecast = forecast_decomposition(
            train_result,
            horizon=holdout_periods,
            cyclic_mode=cyclic_mode,
            freq=freq,
        )
    except ValueError as exc:
        return {
            "available": False,
            "reason": f"Uji holdout tidak dapat dijalankan: {exc}",
        }

    actual = pd.to_numeric(test_df["Y"], errors="coerce").to_numpy(dtype=float)
    pred = holdout_forecast["Ramalan"].to_numpy(dtype=float)
    error = actual - pred
    abs_error = np.abs(error)

    valid_mask = np.isfinite(actual) & np.isfinite(pred)
    if not np.any(valid_mask):
        return {
            "available": False,
            "reason": "Seluruh nilai aktual pada periode holdout bernilai kosong (NaN).",
        }

    e_v = error[valid_mask]
    y_v = actual[valid_mask]
    mse = float(np.mean(e_v**2))
    rmse = float(np.sqrt(mse))
    mad = float(np.mean(np.abs(e_v)))
    nonzero_v = ~np.isclose(y_v, 0.0, atol=1e-12)
    mape = (
        float(np.mean(np.abs(e_v[nonzero_v]) / np.abs(y_v[nonzero_v])) * 100.0)
        if np.any(nonzero_v)
        else np.nan
    )

    pct_err = np.where(
        valid_mask & ~np.isclose(actual, 0.0, atol=1e-12),
        abs_error / np.abs(actual) * 100.0,
        np.nan,
    )

    comparison_df = pd.DataFrame(
        {
            "Periode": test_df["Periode"],
            "tanggal_periode": test_df["tanggal_periode"],
            "t": test_df["t"],
            "Aktual": actual,
            "Ramalan_Holdout": pred,
            "Error": error,
            "Abs_Error": abs_error,
            "Pct_Error": pct_err,
        }
    )

    return {
        "available": True,
        "train_periods": len(train_df),
        "holdout_periods": holdout_periods,
        "comparison_df": comparison_df,
        "train_result": train_result,
        "metrics": {
            "n_eval": int(np.sum(valid_mask)),
            "MSE": mse,
            "RMSE": rmse,
            "MAD": mad,
            "MAPE": mape,
        },
    }


def generate_decomposition_summary(
    decomp_result: dict[str, Any], freq: str = "Bulanan"
) -> str:
    """Menyusun kesimpulan otomatis hasil dekomposisi dalam Bahasa Indonesia."""
    reg = decomp_result["regression"]
    seasonal_df = decomp_result["seasonal_table"]
    metrics = decomp_result["metrics"]
    target_col = decomp_result["target_col"]

    b = float(reg["b"])
    a = float(reg["a"])
    satuan_waktu = "bulan" if freq == "Bulanan" else "hari"

    if abs(b) < 1e-6:
        arah_tren = "cenderung datar (stabil)"
    elif b > 0:
        arah_tren = f"mengalami tren **naik** sebesar +{format_angka_id(b, 3)} per {satuan_waktu}"
    else:
        arah_tren = f"mengalami tren **turun** sebesar {format_angka_id(b, 3)} per {satuan_waktu}"

    idx_max = seasonal_df["SI"].idxmax()
    idx_min = seasonal_df["SI"].idxmin()
    row_max = seasonal_df.loc[idx_max]
    row_min = seasonal_df.loc[idx_min]

    diff_max_pct = (float(row_max["SI"]) - 1.0) * 100.0
    diff_min_pct = (1.0 - float(row_min["SI"])) * 100.0

    ts_status = (
        "berada dalam batas kendali (-4 s.d. +4), menandakan model tidak bias secara sistematis"
        if metrics["TS_in_control_final"]
        else "keluar dari batas kendali (-4 s.d. +4), sehingga perlu kehati-hatian terhadap pergeseran pola"
    )

    return (
        f"Berdasarkan dekomposisi multiplikatif pada variabel **{target_col}** ({freq.lower()}), "
        f"garis tren linear **CMAT = {format_angka_id(a, 3)} + ({format_angka_id(b, 3)})X** menunjukkan bahwa "
        f"data {arah_tren}. Pola musiman terkuat terjadi pada **{row_max['Musim']}** "
        f"dengan indeks musiman (SI) tertinggi sebesar **{format_angka_id(row_max['SI'], 3)}** "
        f"({format_angka_id(diff_max_pct, 1)}% di atas rata-rata musiman), sedangkan titik terendah "
        f"terjadi pada **{row_min['Musim']}** dengan SI sebesar **{format_angka_id(row_min['SI'], 3)}** "
        f"({format_angka_id(diff_min_pct, 1)}% di bawah rata-rata musiman). "
        f"Tingkat akurasi in-sample menghasilkan **MAPE {format_angka_id(metrics['MAPE'], 2)}%** "
        f"dan **MSE {format_angka_id(metrics['MSE'], 2)}**, dengan Tracking Signal akhir sebesar "
        f"**{format_angka_id(metrics['TS_final'], 2)}** ({ts_status})."
    )


def generate_forecast_summary(
    decomp_result: dict[str, Any],
    forecast_df: pd.DataFrame,
    cyclic_mode: str,
) -> str:
    """Menyusun kesimpulan otomatis hasil peramalan dalam Bahasa Indonesia."""
    target_col = decomp_result["target_col"]
    seasonal_df = decomp_result["seasonal_table"]
    b = float(decomp_result["regression"]["b"])

    first_row = forecast_df.iloc[0]
    last_row = forecast_df.iloc[-1]
    peak_row = forecast_df.loc[forecast_df["Ramalan"].idxmax()]
    trough_row = forecast_df.loc[forecast_df["Ramalan"].idxmin()]

    idx_max_si = seasonal_df["SI"].idxmax()
    idx_min_si = seasonal_df["SI"].idxmin()
    row_max_si = seasonal_df.loc[idx_max_si]
    row_min_si = seasonal_df.loc[idx_min_si]

    arah = "meningkat" if b > 0 else "menurun" if b < 0 else "stabil"
    c_desc = (
        f"faktor siklis terakhir (C = {format_angka_id(first_row['C'], 4)})"
        if "terakhir" in cyclic_mode.lower()
        else "asumsi siklis netral (C = 1)"
    )

    return (
        f"Peramalan **{len(forecast_df)} periode ke depan** untuk **{target_col}** menggunakan {c_desc} "
        f"dan tren jangka panjang yang **{arah}** (b = {format_angka_id(b, 3)}). "
        f"Pada periode pertama (**{first_row['Periode']}**), nilai ramalan adalah "
        f"**{format_angka_id(first_row['Ramalan'], 2)}** (rentang wajar: "
        f"{format_angka_id(first_row['Batas_Bawah'], 2)} s.d. {format_angka_id(first_row['Batas_Atas'], 2)}). "
        f"Dalam horizon ini, nilai ramalan tertinggi diproyeksikan pada **{peak_row['Periode']}** "
        f"(**{format_angka_id(peak_row['Ramalan'], 2)}**) dan terendah pada **{trough_row['Periode']}** "
        f"(**{format_angka_id(trough_row['Ramalan'], 2)}**), sejalan dengan indeks musiman tertinggi "
        f"di **{row_max_si['Musim']}** ({format_angka_id(row_max_si['SI'], 3)}) dan terendah di "
        f"**{row_min_si['Musim']}** ({format_angka_id(row_min_si['SI'], 3)}). "
        f"Pada akhir horizon (**{last_row['Periode']}**), ramalan berada di angka "
        f"**{format_angka_id(last_row['Ramalan'], 2)}**."
    )


def _style_worksheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    header_fill: PatternFill,
    header_font: Font,
    summary_fill: PatternFill,
    summary_font: Font,
    thin_border: Border,
    summary_rows: set[int] | None = None,
    col_formats: dict[int, str] | None = None,
) -> None:
    """Menerapkan gaya tabel, format angka, pembekuan baris judul, dan lebar kolom otomatis."""
    summary_rows = summary_rows or set()
    col_formats = col_formats or {}

    for row_idx, row in enumerate(ws.iter_rows(), start=1):
        is_header = row_idx == 1
        is_summary = row_idx in summary_rows
        for col_idx, cell in enumerate(row, start=1):
            cell.border = thin_border
            if is_header:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                if is_summary:
                    cell.fill = summary_fill
                    cell.font = summary_font
                if col_idx in col_formats and cell.value is not None:
                    cell.number_format = col_formats[col_idx]

    ws.freeze_panes = "A2"

    for col_cells in ws.columns:
        max_len = 0
        for cell in col_cells:
            val_str = str(cell.value) if cell.value is not None else ""
            # Rumus Excel bisa panjang, estimasikan lebar tampilan nilai bukan teks rumus
            if val_str.startswith("="):
                max_len = max(max_len, 14)
            else:
                max_len = max(max_len, len(val_str))
        col_letter = col_cells[0].column_letter
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 40)


def _to_excel_num(val: Any) -> float | int | None:
    """Mengonversi nilai numerik ke float/int Python atau None bila NaN."""
    if val is None or (isinstance(val, (float, np.floating)) and not np.isfinite(val)):
        return None
    if isinstance(val, (int, np.integer)):
        return int(val)
    return float(val)


def export_results_to_excel(
    decomp_result: dict[str, Any],
    forecast_df: pd.DataFrame,
    holdout_result: dict[str, Any] | None = None,
    cleaning_report: dict[str, Any] | None = None,
    freq: str = "Bulanan",
    cyclic_mode: str = "C = 1",
    region_label: str | None = None,
) -> bytes:
    """Mengekspor seluruh tabel langkah dekomposisi, evaluasi, holdout, dan peramalan
    ke berkas Excel (.xlsx) lengkap dengan rumus Excel aktif.
    """
    tbl = decomp_result["table"].reset_index(drop=True)
    seasonal_df = decomp_result["seasonal_table"].reset_index(drop=True)
    m = int(decomp_result["season_length"])
    n = len(tbl)
    half = m // 2

    valid_cma_idx = np.where(np.isfinite(tbl["CMA"].to_numpy(dtype=float)))[0]
    r_cma_start = int(valid_cma_idx[0]) + 2 if len(valid_cma_idx) > 0 else half + 2
    r_cma_end = int(valid_cma_idx[-1]) + 2 if len(valid_cma_idx) > 0 else n - half + 1
    r_sum_dec = n + 2
    r_eval_sum = n + 2
    r_si_total = m + 2

    valid_cf_idx = np.where(np.isfinite(tbl["CF"].to_numpy(dtype=float)))[0]
    last_cf_row = int(valid_cf_idx[-1]) + 2 if len(valid_cf_idx) > 0 else r_cma_end

    valid_eval_idx = np.where(np.isfinite(tbl["Tracking_Signal"].to_numpy(dtype=float)))[0]
    last_eval_row = int(valid_eval_idx[-1]) + 2 if len(valid_eval_idx) > 0 else r_cma_end

    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    summary_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    summary_font = Font(bold=True, color="0F172A")
    thin_side = Side(style="thin", color="CBD5E1")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # 1. Sheet Ringkasan (dibuat di urutan pertama, rumus menunjuk sheet lain)
    ws_ring = wb.active
    ws_ring.title = "Ringkasan"
    ws_ring.append(["Parameter / Metrik", "Nilai"])

    ringkasan_entries: list[tuple[str, Any, str]] = [
        ("Variabel Target", decomp_result["target_col"], "@"),
        ("Frekuensi Agregasi", freq, "@"),
        ("Panjang Musim (m)", m, "0"),
        ("Faktor Siklis Peramalan", cyclic_mode, "@"),
        (
            "Nilai C Digunakan",
            1 if "terakhir" not in cyclic_mode.lower() else f"='Tabel Dekomposisi'!J{last_cf_row}",
            "0.0000",
        ),
        ("Jumlah Periode Total (n)", f"=COUNT('Tabel Dekomposisi'!B2:B{n + 1})", "0"),
        ("Jumlah CMA (n_c)", f"=COUNT('Tabel Dekomposisi'!E{r_cma_start}:E{r_cma_end})", "0"),
        ("SUM(X)", f"='Tabel Dekomposisi'!F{r_sum_dec}", "#,##0"),
        ("SUM(CMA)", f"='Tabel Dekomposisi'!E{r_sum_dec}", "#,##0.000"),
        ("SUM(X^2)", f"='Tabel Dekomposisi'!G{r_sum_dec}", "#,##0"),
        ("SUM(X*CMA)", f"='Tabel Dekomposisi'!H{r_sum_dec}", "#,##0.000"),
        ("Kemiringan Tren (b)", "=(B8*B12-B9*B10)/(B8*B11-B9^2)", "0.0000"),
        ("Intersep Tren (a)", "=(B10-B13*B9)/B8", "0.0000"),
        ("SD Irregular (SD(I))", f"=STDEV('Tabel Dekomposisi'!M{r_cma_start}:M{r_cma_end})", "0.0000"),
        ("CF Terakhir", f"='Tabel Dekomposisi'!J{last_cf_row}", "0.0000"),
        ("MSE (In-Sample)", f"='Evaluasi Fitted'!J{r_eval_sum}", "#,##0.000"),
        ("RMSE (In-Sample)", "=SQRT(B17)", "#,##0.000"),
        ("MAD (In-Sample)", f"='Evaluasi Fitted'!F{r_eval_sum}", "#,##0.000"),
        ("MAPE (%) (In-Sample)", f"='Evaluasi Fitted'!G{r_eval_sum}", "0.00"),
        ("RSFE Akhir", f"='Evaluasi Fitted'!H{last_eval_row}", "#,##0.000"),
        ("Tracking Signal Akhir", f"='Evaluasi Fitted'!I{last_eval_row}", "0.000"),
    ]

    has_holdout = bool(holdout_result and holdout_result.get("available"))
    if has_holdout:
        h_len = len(holdout_result["comparison_df"])
        r_h_sum = h_len + 2
        row_h_mse = len(ringkasan_entries) + 3  # B24
        ringkasan_entries.extend(
            [
                ("Holdout - Periode Uji", f"=COUNT('Uji Holdout'!B2:B{h_len + 1})", "0"),
                ("Holdout - MSE", f"='Uji Holdout'!H{r_h_sum}", "#,##0.000"),
                ("Holdout - RMSE", f"=SQRT(B{row_h_mse})", "#,##0.000"),
                ("Holdout - MAD", f"='Uji Holdout'!F{r_h_sum}", "#,##0.000"),
                ("Holdout - MAPE (%)", f"='Uji Holdout'!G{r_h_sum}", "0.00"),
            ]
        )

    if region_label:
        ringkasan_entries.append(("Wilayah / Sumber Data", region_label, "@"))

    for idx_r, (label, val, num_fmt) in enumerate(ringkasan_entries, start=2):
        ws_ring.append([label, val])
        ws_ring.cell(row=idx_r, column=2).number_format = num_fmt

    _style_worksheet(ws_ring, header_fill, header_font, summary_fill, summary_font, thin_border)

    # 2. Sheet Tabel Dekomposisi (Langkah 1-6 dengan rumus Excel manual yang ringkas)
    ws_dec = wb.create_sheet("Tabel Dekomposisi")
    ws_dec.append(
        ["Periode", "t", "Y", "MA", "CMA", "X", "X^2", "X*CMA", "CMAT", "CF", "Rasio", "SI", "I", "Indeks Musim"]
    )

    for i, row_data in tbl.iterrows():
        r = i + 2
        t_val = int(row_data["t"])
        y_val = _to_excel_num(row_data["Y"])
        season_idx = int(row_data["season_idx"])

        has_ma = np.isfinite(row_data["MA"])
        has_cma = np.isfinite(row_data["CMA"])
        has_cf = np.isfinite(row_data["CF"])
        has_rasio = np.isfinite(row_data["Rasio"])
        has_i = np.isfinite(row_data["I"])

        if has_ma:
            if m % 2 == 0:
                ma_formula: Any = f"=AVERAGE(C{r - half}:C{r + half - 1})"
            else:
                ma_formula = f"=AVERAGE(C{r - half}:C{r + half})"
        else:
            ma_formula = None

        if has_cma:
            cma_formula: Any = f"=(D{r}+D{r + 1})/2" if m % 2 == 0 else f"=D{r}"
            x_val: Any = int(row_data["X"])
            x2_formula: Any = f"=F{r}^2"
            xy_formula: Any = f"=F{r}*E{r}"
            cmat_formula: Any = f"=Ringkasan!$B$14+Ringkasan!$B$13*F{r}"
        else:
            cma_formula = None
            x_val = None
            x2_formula = None
            xy_formula = None
            cmat_formula = None

        cf_formula = f"=E{r}/I{r}" if has_cf else None
        rasio_formula = f"=C{r}/E{r}" if has_rasio else None
        si_formula = f"=VLOOKUP(N{r},'Indeks Musiman'!$A$2:$E${m + 1},5,FALSE)"
        i_formula = f"=C{r}/(I{r}*L{r}*J{r})" if has_i else None

        ws_dec.append(
            [
                str(row_data["Periode"]),
                t_val,
                y_val,
                ma_formula,
                cma_formula,
                x_val,
                x2_formula,
                xy_formula,
                cmat_formula,
                cf_formula,
                rasio_formula,
                si_formula,
                i_formula,
                season_idx,
            ]
        )

    # Baris ringkasan jumlah & rata-rata di bawah Tabel Dekomposisi
    ws_dec.append(
        [
            "Jumlah / Rata-rata",
            None,
            f"=AVERAGE(C2:C{n + 1})",
            None,
            f"=SUM(E{r_cma_start}:E{r_cma_end})",
            f"=SUM(F{r_cma_start}:F{r_cma_end})",
            f"=SUM(G{r_cma_start}:G{r_cma_end})",
            f"=SUM(H{r_cma_start}:H{r_cma_end})",
            f"=SUM(I{r_cma_start}:I{r_cma_end})",
            f"=AVERAGE(J{r_cma_start}:J{r_cma_end})",
            None,
            f"=AVERAGE(L2:L{n + 1})",
            f"=AVERAGE(M{r_cma_start}:M{r_cma_end})",
            None,
        ]
    )
    _style_worksheet(
        ws_dec,
        header_fill,
        header_font,
        summary_fill,
        summary_font,
        thin_border,
        summary_rows={r_sum_dec},
        col_formats={
            2: "0",
            3: "#,##0.000",
            4: "#,##0.000",
            5: "#,##0.000",
            6: "#,##0",
            7: "#,##0",
            8: "#,##0.000",
            9: "#,##0.000",
            10: "0.0000",
            11: "0.0000",
            12: "0.0000",
            13: "0.0000",
            14: "0",
        },
    )

    # 3. Sheet Indeks Musiman (CFA dan SI dengan rumus AVERAGEIF & SUM)
    ws_si = wb.create_sheet("Indeks Musiman")
    ws_si.append(["Indeks Musim", "Musim", "Jumlah Rasio", "CFA", "SI"])
    for j_idx, row_si in seasonal_df.iterrows():
        r = j_idx + 2
        s_idx = int(row_si["season_idx"])
        ws_si.append(
            [
                s_idx,
                str(row_si["Musim"]),
                f"=COUNTIFS('Tabel Dekomposisi'!$N$2:$N${n + 1},A{r},'Tabel Dekomposisi'!$K$2:$K${n + 1},\"<>\")",
                f"=AVERAGEIF('Tabel Dekomposisi'!$N$2:$N${n + 1},A{r},'Tabel Dekomposisi'!$K$2:$K${n + 1})",
                f"=D{r}/$D${r_si_total}*Ringkasan!$B$4",
            ]
        )
    ws_si.append(
        [
            None,
            "Total",
            f"=SUM(C2:C{m + 1})",
            f"=SUM(D2:D{m + 1})",
            f"=SUM(E2:E{m + 1})",
        ]
    )
    _style_worksheet(
        ws_si,
        header_fill,
        header_font,
        summary_fill,
        summary_font,
        thin_border,
        summary_rows={r_si_total},
        col_formats={1: "0", 3: "0", 4: "0.0000", 5: "0.0000"},
    )

    # 4. Sheet Evaluasi Fitted (rumus manual bersih tanpa IF berulang)
    ws_eval = wb.create_sheet("Evaluasi Fitted")
    ws_eval.append(
        ["Periode", "t", "Y Aktual", "Y Ramalan (Fitted)", "Error", "|Error|", "APE (%)", "RSFE", "Tracking Signal", "Error^2"]
    )
    first_eval_seen = False
    first_eval_row = r_cma_start
    for i, row_data in tbl.iterrows():
        r = i + 2
        has_fitted = np.isfinite(row_data["Fitted"])
        has_err = np.isfinite(row_data["Error"])
        has_ape = np.isfinite(row_data["Pct_Error"])
        y_val_num = row_data["Y"]

        fitted_f = (
            f"='Tabel Dekomposisi'!I{r}*'Tabel Dekomposisi'!L{r}*'Tabel Dekomposisi'!J{r}"
            if has_fitted
            else None
        )
        if has_err:
            if not first_eval_seen:
                first_eval_seen = True
                first_eval_row = r
            err_f: Any = f"=C{r}-D{r}"
            abs_err_f: Any = f"=ABS(E{r})"
            rsfe_f: Any = f"=SUM($E${first_eval_row}:E{r})"
            ts_f: Any = f"=H{r}/Ringkasan!$B$19"
            err2_f: Any = f"=E{r}^2"
        else:
            err_f = None
            abs_err_f = None
            rsfe_f = None
            ts_f = None
            err2_f = None

        if has_ape:
            ape_f: Any = f"=F{r}/C{r}*100" if y_val_num > 0 else f"=F{r}/ABS(C{r})*100"
        else:
            ape_f = None

        ws_eval.append(
            [
                f"='Tabel Dekomposisi'!A{r}",
                f"='Tabel Dekomposisi'!B{r}",
                f"='Tabel Dekomposisi'!C{r}",
                fitted_f,
                err_f,
                abs_err_f,
                ape_f,
                rsfe_f,
                ts_f,
                err2_f,
            ]
        )
    ws_eval.append(
        [
            "Ringkasan / Rata-rata",
            None,
            None,
            None,
            None,
            f"=AVERAGE(F2:F{n + 1})",
            f"=AVERAGE(G2:G{n + 1})",
            None,
            None,
            f"=AVERAGE(J2:J{n + 1})",
        ]
    )
    _style_worksheet(
        ws_eval,
        header_fill,
        header_font,
        summary_fill,
        summary_font,
        thin_border,
        summary_rows={r_eval_sum},
        col_formats={
            2: "0",
            3: "#,##0.000",
            4: "#,##0.000",
            5: "#,##0.000",
            6: "#,##0.000",
            7: "0.00",
            8: "#,##0.000",
            9: "0.000",
            10: "#,##0.000",
        },
    )

    # 5. Sheet Peramalan (F = T x SI x C x 1 dan pita F x (1 +/- 2*SD(I)))
    ws_fc = wb.create_sheet("Peramalan")
    ws_fc.append(
        ["Periode", "t", "X", "Indeks Musim", "Musim", "T", "SI", "C", "Ramalan", "Batas Bawah (95%)", "Batas Atas (95%)"]
    )
    fc_reset = forecast_df.reset_index(drop=True)
    x_offset = half + 1
    for i, row_fc in fc_reset.iterrows():
        r = i + 2
        f_val = float(row_fc["Ramalan"])
        if f_val >= 0:
            low_f = f"=I{r}*(1-2*Ringkasan!$B$15)"
            high_f = f"=I{r}*(1+2*Ringkasan!$B$15)"
        else:
            low_f = f"=I{r}*(1+2*Ringkasan!$B$15)"
            high_f = f"=I{r}*(1-2*Ringkasan!$B$15)"

        ws_fc.append(
            [
                str(row_fc["Periode"]),
                int(row_fc["t"]),
                f"=B{r}-{x_offset}",
                int(row_fc["season_idx"]),
                str(row_fc["Musim"]),
                f"=Ringkasan!$B$14+Ringkasan!$B$13*C{r}",
                f"=VLOOKUP(D{r},'Indeks Musiman'!$A$2:$E${m + 1},5,FALSE)",
                "=Ringkasan!$B$6",
                f"=F{r}*G{r}*H{r}",
                low_f,
                high_f,
            ]
        )
    _style_worksheet(
        ws_fc,
        header_fill,
        header_font,
        summary_fill,
        summary_font,
        thin_border,
        col_formats={
            2: "0",
            3: "0",
            4: "0",
            6: "#,##0.000",
            7: "0.0000",
            8: "0.0000",
            9: "#,##0.00",
            10: "#,##0.00",
            11: "#,##0.00",
        },
    )

    # 6. Sheet Uji Holdout (dengan rumus error & parameter model latih)
    if has_holdout:
        ws_ho = wb.create_sheet("Uji Holdout")
        comp_df = holdout_result["comparison_df"].reset_index(drop=True)
        train_res = holdout_result["train_result"]
        train_reg = train_res["regression"]
        train_si_df = train_res["seasonal_table"].reset_index(drop=True)
        h_len = len(comp_df)
        r_h_sum = h_len + 2

        ws_ho.append(
            [
                "Periode", "t", "Aktual", "Ramalan", "Error", "|Error|", "APE (%)", "Error^2", "Indeks Musim",
                "", "Parameter Latih Holdout", "Nilai",
            ]
        )

        c_holdout = (
            float(train_res["metrics"]["last_CF"])
            if "terakhir" in cyclic_mode.lower()
            else 1.0
        )
        max_rows_ho = max(h_len, 5 + m)
        for idx_r in range(max_rows_ho):
            r = idx_r + 2
            left_cells: list[Any] = [None] * 9
            if idx_r < h_len:
                row_ho = comp_df.iloc[idx_r]
                t_ho = int(row_ho["t"])
                akt_val = row_ho["Aktual"]
                has_akt = np.isfinite(akt_val)
                s_ho = (
                    int(pd.to_datetime(row_ho["tanggal_periode"]).month)
                    if freq == "Bulanan"
                    else int(pd.to_datetime(row_ho["tanggal_periode"]).dayofweek + 1)
                )
                ramalan_ho_f = f"=($L$2+$L$3*(B{r}-{x_offset}))*VLOOKUP(I{r},$K$7:$L${6 + m},2,FALSE)*$L$4"
                if has_akt:
                    err_ho_f: Any = f"=C{r}-D{r}"
                    abs_ho_f: Any = f"=ABS(E{r})"
                    err2_ho_f: Any = f"=E{r}^2"
                    if not np.isclose(akt_val, 0.0, atol=1e-12):
                        ape_ho_f: Any = f"=F{r}/C{r}*100" if akt_val > 0 else f"=F{r}/ABS(C{r})*100"
                    else:
                        ape_ho_f = None
                else:
                    err_ho_f = None
                    abs_ho_f = None
                    ape_ho_f = None
                    err2_ho_f = None

                left_cells = [
                    str(row_ho["Periode"]),
                    t_ho,
                    _to_excel_num(akt_val),
                    ramalan_ho_f,
                    err_ho_f,
                    abs_ho_f,
                    ape_ho_f,
                    err2_ho_f,
                    s_ho,
                ]

            right_cells: list[Any] = [None, None, None]
            if r == 2:
                right_cells = [None, "a (Latih)", float(train_reg["a"])]
            elif r == 3:
                right_cells = [None, "b (Latih)", float(train_reg["b"])]
            elif r == 4:
                right_cells = [None, "C (Holdout)", float(c_holdout)]
            elif r == 6:
                right_cells = [None, "Indeks Musim (Latih)", "SI (Latih)"]
            elif 7 <= r <= 6 + m:
                si_item = train_si_df.iloc[r - 7]
                right_cells = [None, int(si_item["season_idx"]), float(si_item["SI"])]

            ws_ho.append(left_cells + right_cells)

        # Pastikan baris ringkasan Holdout tepat di r_h_sum = h_len + 2
        ws_ho.cell(row=r_h_sum, column=1, value="Ringkasan Holdout")
        ws_ho.cell(row=r_h_sum, column=6, value=f"=AVERAGE(F2:F{h_len + 1})")
        ws_ho.cell(row=r_h_sum, column=7, value=f"=AVERAGE(G2:G{h_len + 1})")
        ws_ho.cell(row=r_h_sum, column=8, value=f"=AVERAGE(H2:H{h_len + 1})")

        _style_worksheet(
            ws_ho,
            header_fill,
            header_font,
            summary_fill,
            summary_font,
            thin_border,
            summary_rows={r_h_sum},
            col_formats={
                2: "0",
                3: "#,##0.00",
                4: "#,##0.00",
                5: "#,##0.00",
                6: "#,##0.00",
                7: "0.00",
                8: "#,##0.000",
                9: "0",
                12: "0.0000",
            },
        )
        ws_ho.cell(row=6, column=11).fill = header_fill
        ws_ho.cell(row=6, column=11).font = header_font
        ws_ho.cell(row=6, column=12).fill = header_fill
        ws_ho.cell(row=6, column=12).font = header_font

    # 7. Sheet Laporan Pembersihan Data (jika tersedia)
    if cleaning_report is not None:
        ws_na = wb.create_sheet("Laporan Nilai Kosong")
        miss_df = cleaning_report["missing_summary"]
        ws_na.append(list(miss_df.columns))
        for _, mrow in miss_df.iterrows():
            ws_na.append([str(mrow["Kolom"]), int(mrow["Kosong Awal"]), int(mrow["Kosong Setelah Pembersihan"]), float(mrow["Persentase Kosong (%)"])])
        _style_worksheet(
            ws_na,
            header_fill,
            header_font,
            summary_fill,
            summary_font,
            thin_border,
            col_formats={2: "#,##0", 3: "#,##0", 4: "0.00"},
        )

        fixes_df = cleaning_report["multidot_fixes"]
        if not fixes_df.empty:
            ws_fix = wb.create_sheet("Perbaikan Multi-Titik")
            ws_fix.append(list(fixes_df.columns))
            for _, frow in fixes_df.iterrows():
                ws_fix.append(
                    [
                        str(frow["No"]),
                        str(frow["Kolom"]),
                        str(frow["Nilai Asli"]),
                        _to_excel_num(frow["Nilai Perbaikan"]),
                        str(frow["Status"]),
                    ]
                )
            _style_worksheet(
                ws_fix,
                header_fill,
                header_font,
                summary_fill,
                summary_font,
                thin_border,
                col_formats={4: "#,##0.0000"},
            )

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()
