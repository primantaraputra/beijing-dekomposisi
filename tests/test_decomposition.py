"""Pengujian unit dan uji penerimaan untuk modul decomposition.py (Dataset ISPU DKI Jakarta)."""

from __future__ import annotations

import io
from pathlib import Path
import re

import numpy as np
import openpyxl
import pandas as pd
import pytest

from decomposition import (
    DEFAULT_FILTER_END_YEAR,
    DEFAULT_FILTER_START_YEAR,
    JAKARTA_REGION_DATASETS,
    aggregate_time_series,
    decompose_multiplicative,
    evaluate_holdout,
    export_results_to_excel,
    filter_by_year_range,
    forecast_decomposition,
    inspect_irregular_anomalies,
    klasifikasi_ispu,
    load_and_clean_data,
)

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_PATH = PROJECT_ROOT / "data" / "ispu_dki_all.csv"


@pytest.fixture(scope="module")
def default_cleaned_data():
    """Memuat dan membersihkan dataset default data/ispu_dki_all.csv sekali per modul uji."""
    assert DATA_PATH.exists(), f"Dataset default tidak ditemukan di {DATA_PATH}"
    return load_and_clean_data(DATA_PATH)


@pytest.fixture(scope="module")
def default_jakarta_2021_2024(default_cleaned_data):
    """Menjalankan filter 2021–2024, agregasi bulanan, dan dekomposisi multiplikatif untuk pm25."""
    df_clean, _ = default_cleaned_data
    df_sub = filter_by_year_range(
        df_clean,
        start_year=DEFAULT_FILTER_START_YEAR,
        end_year=DEFAULT_FILTER_END_YEAR,
    )
    agg_df, low_cov_df, warnings_list = aggregate_time_series(
        df_sub, target_col="pm25", freq="Bulanan"
    )
    decomp = decompose_multiplicative(agg_df, season_length=12, target_col="pm25")
    return df_sub, agg_df, low_cov_df, warnings_list, decomp


def test_dataset_cleaning_and_jakarta_structure(default_cleaned_data, default_jakarta_2021_2024):
    """Memverifikasi ukuran data mentah Jakarta, kolom target, dan kelengkapan 2021–2024."""
    df_clean, report = default_cleaned_data
    df_sub, agg_df, low_cov_df, warnings_list, _ = default_jakarta_2021_2024

    assert len(df_clean) == 1520
    assert report["years_available"] == [2021, 2022, 2023, 2024, 2025]
    assert report["separator_detected"] == ","
    assert report["pm25_col"] == "pm25"
    assert "pm25" in report["available_targets"]
    assert "pm10" in report["available_targets"]
    assert "max" in report["available_targets"]
    assert "stasiun" not in report["available_targets"]
    assert "categori" not in report["available_targets"]
    assert len(report["stations_available"]) == 5

    # Filter 2021–2024 menghasilkan 1.461 hari dan 48 bulan penuh tanpa bulan < 70%
    assert len(df_sub) == 1461
    assert len(agg_df) == 48
    assert agg_df["Periode"].iloc[0] == "Jan 2021"
    assert agg_df["Periode"].iloc[-1] == "Des 2024"
    assert low_cov_df.empty
    assert warnings_list == []


def test_acceptance_cma_and_regression_coefficients(default_jakarta_2021_2024):
    """Memverifikasi jumlah CMA = 36 (Jul 2021 - Jun 2024) serta koefisien a dan b."""
    _, _, _, _, decomp = default_jakarta_2021_2024
    tbl = decomp["table"]
    reg = decomp["regression"]

    valid_cma = tbl[tbl["CMA"].notna()]
    assert reg["nc"] == 36
    assert len(valid_cma) == 36
    assert valid_cma["Periode"].iloc[0] == "Jul 2021"
    assert valid_cma["Periode"].iloc[-1] == "Jun 2024"
    assert reg["sum_x"] == pytest.approx(630.0, abs=1e-6)
    assert reg["sum_x2"] == pytest.approx(14910.0, abs=1e-6)
    assert reg["a"] == pytest.approx(94.2827, abs=0.01)
    assert reg["b"] == pytest.approx(-0.1254, abs=0.005)


def test_acceptance_seasonal_indices(default_jakarta_2021_2024):
    """Memverifikasi pola musiman Jakarta (puncak musim kemarau Jul, terendah musim hujan Feb)."""
    _, _, _, _, decomp = default_jakarta_2021_2024
    seasonal_df = decomp["seasonal_table"]

    expected_si = {
        1: 0.7988,
        2: 0.7685,
        3: 0.8449,
        4: 0.9352,
        5: 1.1145,
        6: 1.1390,
        7: 1.2619,
        8: 1.1291,
        9: 1.1386,
        10: 1.0833,
        11: 0.9091,
        12: 0.8772,
    }
    si_map = dict(zip(seasonal_df["season_idx"], seasonal_df["SI"]))
    for bulan_idx, target_si in expected_si.items():
        assert si_map[bulan_idx] == pytest.approx(target_si, abs=0.005)

    assert float(seasonal_df["SI"].sum()) == pytest.approx(12.0, abs=1e-6)
    assert int(seasonal_df.loc[seasonal_df["SI"].idxmax(), "season_idx"]) == 7
    assert int(seasonal_df.loc[seasonal_df["SI"].idxmin(), "season_idx"]) == 2


def test_acceptance_2025_forecast_and_fit_metrics(default_jakarta_2021_2024):
    """Memverifikasi ramalan Jan–Jul 2025 (C = 1), kategori ISPU, serta MAPE dan MSE in-sample."""
    _, _, _, _, decomp = default_jakarta_2021_2024
    forecast_df = forecast_decomposition(
        decomp, horizon=12, cyclic_mode="C = 1", freq="Bulanan"
    )
    jan_2025 = forecast_df.iloc[0]
    jul_2025 = forecast_df.iloc[6]

    assert jan_2025["Periode"] == "Jan 2025"
    assert jan_2025["T"] == pytest.approx(89.0172, abs=0.01)
    assert jan_2025["Ramalan"] == pytest.approx(71.1045, abs=0.02)
    assert klasifikasi_ispu(jan_2025["Ramalan"]) == "Sedang"

    assert jul_2025["Periode"] == "Jul 2025"
    assert jul_2025["Ramalan"] == pytest.approx(111.3853, abs=0.02)
    assert klasifikasi_ispu(jul_2025["Ramalan"]) == "Tidak Sehat"

    metrics = decomp["metrics"]
    assert metrics["MAPE"] == pytest.approx(7.08, abs=0.02)
    assert metrics["MSE"] == pytest.approx(62.27, abs=0.05)
    assert metrics["TS_in_control_final"] is True


def test_excel_multidot_corruption_repair():
    """Memverifikasi perbaikan otomatis nilai rusak multi-titik dari ekspor Excel pemisah ';'."""
    sample_csv = "\n".join(
        [
            "No;year;month;day;hour;pm2.5;DEWP;TEMP;PRES;cbwd;Iws;Is;Ir",
            "7603;2010;11;13;18;10;-13;1;1.029.666.667;NW;161.4;0;0",
            "7604;2010;11;13;19;26;-11;0;1.032.333.333;NW;164.53;0;0",
            "42428;2014;11;3;19;34;-5;1.466.666.667;1018;cv;0.89;0;0",
            "42429;2014;11;3;20;40;1;9.333.333.333;1018;cv;1.78;0;0",
            "42430;2014;11;3;21;NA;0;5.555.555;5.555.555.555;cv;2.67;0;0",
        ]
    ).encode("utf-8")

    df_clean, report = load_and_clean_data(sample_csv)
    assert report["separator_detected"] == ";"
    assert report["multidot_count"] >= 4
    assert df_clean.loc[df_clean["No"] == 7603, "PRES"].iloc[0] == pytest.approx(1029.67, abs=0.01)
    assert df_clean.loc[df_clean["No"] == 42428, "TEMP"].iloc[0] == pytest.approx(14.67, abs=0.01)
    assert np.isnan(df_clean.loc[df_clean["No"] == 42430, "PRES"].iloc[0])


def test_negative_target_adds_advisory_warning():
    """Memverifikasi peringatan metodologis saat target memiliki nilai nol atau negatif."""
    dates = pd.date_range("2021-01-01", periods=36, freq="MS")
    neg_df = pd.DataFrame(
        {
            "Periode": [d.strftime("%Y-%m") for d in dates],
            "tanggal_periode": dates,
            "season_idx": dates.month,
            "season_label": dates.month.astype(str),
            "t": np.arange(1, 37),
            "Y": np.linspace(-5.0, 25.0, 36),
        }
    )
    decomp_neg = decompose_multiplicative(neg_df, season_length=12, target_col="suhu")
    assert any("nol atau negatif" in w for w in decomp_neg["warnings"])
    assert np.isfinite(decomp_neg["metrics"]["MSE"])


def test_daily_decomposition_handles_nan_days(default_jakarta_2021_2024):
    """Memverifikasi dekomposisi harian (m = 7) pada ISPU Jakarta tetap mulus meski ada hari NA."""
    df_sub, _, _, _, _ = default_jakarta_2021_2024
    agg_daily, _, _ = aggregate_time_series(df_sub, target_col="pm25", freq="Harian")
    assert agg_daily["Y"].isna().sum() == 4

    decomp_daily = decompose_multiplicative(agg_daily, season_length=7, target_col="pm25")
    assert decomp_daily["seasonal_table"]["SI"].sum() == pytest.approx(7.0, abs=1e-6)
    assert np.isfinite(decomp_daily["metrics"]["MSE"])
    assert np.isfinite(decomp_daily["metrics"]["MAPE"])

    fc_daily = forecast_decomposition(
        decomp_daily, horizon=7, cyclic_mode="Nilai C terakhir", freq="Harian"
    )
    assert len(fc_daily) == 7
    assert np.all(np.isfinite(fc_daily["Ramalan"]))

    xlsx_daily = export_results_to_excel(
        decomp_daily, fc_daily, freq="Harian", cyclic_mode="Nilai C terakhir"
    )
    wb_d = openpyxl.load_workbook(io.BytesIO(xlsx_daily), data_only=False)
    assert wb_d["Tabel Dekomposisi"]["D5"].value == "=AVERAGE(C2:C8)"
    assert wb_d["Tabel Dekomposisi"]["E5"].value == "=D5"


def test_holdout_and_excel_export(default_jakarta_2021_2024):
    """Memverifikasi uji holdout 12 periode terakhir (2024) dan ekspor file Excel multi-sheet."""
    _, agg_df, _, _, decomp = default_jakarta_2021_2024
    holdout = evaluate_holdout(
        agg_df,
        season_length=12,
        holdout_periods=12,
        cyclic_mode="C = 1",
        freq="Bulanan",
        target_col="pm25",
    )
    assert holdout["available"] is True
    assert holdout["train_periods"] == 36
    assert len(holdout["comparison_df"]) == 12
    assert holdout["metrics"]["MAPE"] == pytest.approx(10.69, abs=0.05)

    forecast_df = forecast_decomposition(decomp, horizon=12, cyclic_mode="C = 1", freq="Bulanan")
    xlsx_bytes = export_results_to_excel(
        decomp, forecast_df, holdout_result=holdout, freq="Bulanan", cyclic_mode="C = 1"
    )
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    for expected_sheet in (
        "Ringkasan",
        "Tabel Dekomposisi",
        "Indeks Musiman",
        "Evaluasi Fitted",
        "Peramalan",
        "Uji Holdout",
    ):
        assert expected_sheet in wb.sheetnames

    ws_ring = wb["Ringkasan"]
    assert ws_ring["B6"].value == 1
    assert ws_ring["B13"].value == "=(B8*B12-B9*B10)/(B8*B11-B9^2)"
    assert ws_ring["B14"].value == "=(B10-B13*B9)/B8"
    assert ws_ring["B15"].value == "=STDEV('Tabel Dekomposisi'!M8:M43)"
    assert ws_ring["B18"].value == "=SQRT(B17)"

    ws_dec = wb["Tabel Dekomposisi"]
    assert ws_dec["D8"].value == "=AVERAGE(C2:C13)"
    assert ws_dec["E8"].value == "=(D8+D9)/2"
    assert ws_dec["F8"].value == 0
    assert ws_dec["I8"].value == "=Ringkasan!$B$14+Ringkasan!$B$13*F8"
    assert ws_dec["L2"].value == "=VLOOKUP(N2,'Indeks Musiman'!$A$2:$E$13,5,FALSE)"

    ws_fc = wb["Peramalan"]
    assert ws_fc["C2"].value == "=B2-7"
    assert ws_fc["I2"].value == "=F2*G2*H2"

    # Pastikan tidak ada IF(...) atau ISNUMBER(...) rumit di seluruh workbook
    for sname in wb.sheetnames:
        ws = wb[sname]
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    assert not re.search(r"(?<![A-Z])IF\(", cell.value) and "ISNUMBER(" not in cell.value


def test_short_data_less_than_two_years_raises_error():
    """Memverifikasi pesan error jelas bila data bulanan kurang dari 2 tahun (24 periode)."""
    dates = pd.date_range("2023-01-01", periods=18, freq="MS")
    short_df = pd.DataFrame(
        {
            "Periode": [d.strftime("%Y-%m") for d in dates],
            "tanggal_periode": dates,
            "season_idx": dates.month,
            "season_label": dates.month.astype(str),
            "t": np.arange(1, 19),
            "Y": np.linspace(60.0, 110.0, 18),
        }
    )
    with pytest.raises(ValueError, match="kurang dari 2 tahun"):
        decompose_multiplicative(short_df, season_length=12, target_col="pm25")


def test_invalid_file_errors_have_clear_messages(tmp_path):
    """Memverifikasi pesan error Bahasa Indonesia untuk berkas hilang, kosong, atau kolom salah."""
    with pytest.raises(FileNotFoundError, match="tidak ditemukan"):
        load_and_clean_data(tmp_path / "tidak_ada.csv")

    empty_csv = tmp_path / "kosong.csv"
    empty_csv.write_text("", encoding="utf-8")
    with pytest.raises(ValueError, match="kosong"):
        load_and_clean_data(empty_csv)

    bad_cols = b"id;nilai\n1;100\n2;200\n"
    with pytest.raises(ValueError, match="Kolom waktu wajib"):
        load_and_clean_data(bad_cols)


def test_all_five_jakarta_regions_decompose_cleanly():
    """Memverifikasi seluruh 5 wilayah/stasiun SPKU DKI Jakarta (2021+) berjalan tanpa error."""
    assert len(JAKARTA_REGION_DATASETS) == 6
    for region in JAKARTA_REGION_DATASETS:
        path = PROJECT_ROOT / "data" / region["filename"]
        assert path.exists(), f"Berkas wilayah hilang: {path}"
        df_r, rep_r = load_and_clean_data(path)
        assert rep_r["years_available"][0] == 2021
        assert rep_r["years_available"][-1] == 2025
        df_sub = filter_by_year_range(df_r, 2021, 2024)
        agg_r, _, _ = aggregate_time_series(df_sub, target_col="pm25", freq="Bulanan")
        decomp_r = decompose_multiplicative(agg_r, season_length=12, target_col="pm25")
        assert decomp_r["seasonal_table"]["SI"].sum() == pytest.approx(12.0, abs=1e-6)
        assert np.isfinite(decomp_r["metrics"]["MAPE"])
        fc_r = forecast_decomposition(decomp_r, horizon=12, cyclic_mode="C = 1", freq="Bulanan")
        assert len(fc_r) == 12
        assert np.all(np.isfinite(fc_r["Ramalan"]))
        xl_r = export_results_to_excel(
            decomp_r, fc_r, freq="Bulanan", cyclic_mode="C = 1", region_label=region["label"]
        )
        wb_r = openpyxl.load_workbook(io.BytesIO(xl_r), data_only=False)
        assert "Ringkasan" in wb_r.sheetnames


def test_irregular_inspection_and_custom_csv_target_adaptation(default_jakarta_2021_2024):
    """Memverifikasi pemeriksaan Irregular serta adaptasi unggahan CSV kustom lain."""
    _, _, _, _, decomp = default_jakarta_2021_2024
    diag = inspect_irregular_anomalies(decomp, top_n=5)
    assert diag["mean_I"] == pytest.approx(1.0, abs=0.05)
    assert len(diag["top_deviations"]) == 5

    dates = pd.date_range("2021-01-01", periods=36, freq="MS")
    lines = ["tanggal,Penjualan,Pengunjung,Kota"]
    for i, dt in enumerate(dates):
        lines.append(f"{dt.strftime('%Y-%m-%d')},{100 + i * 2.5:.1f},{500 + (i % 12) * 15},Jakarta")
    df_custom, rep_custom = load_and_clean_data("\n".join(lines).encode("utf-8"))
    assert rep_custom["available_targets"] == ["Penjualan", "Pengunjung"]

    agg_c, _, _ = aggregate_time_series(df_custom, target_col="Pengunjung", freq="Bulanan")
    decomp_c = decompose_multiplicative(agg_c, season_length=12, target_col="Pengunjung")
    fc_c = forecast_decomposition(decomp_c, horizon=3, cyclic_mode="C = 1", freq="Bulanan")
    assert fc_c.iloc[0]["Periode"] == "Jan 2024"
    assert np.all(np.isfinite(fc_c["Ramalan"]))
