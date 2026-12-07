"""Pengujian unit dan uji penerimaan untuk modul decomposition.py."""

from __future__ import annotations

import io
from pathlib import Path
import re

import numpy as np
import openpyxl
import pandas as pd
import pytest

from decomposition import (
    aggregate_time_series,
    decompose_multiplicative,
    evaluate_holdout,
    export_results_to_excel,
    forecast_decomposition,
    inspect_irregular_anomalies,
    load_and_clean_data,
)

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_PATH = PROJECT_ROOT / "data" / "beijing.csv"


@pytest.fixture(scope="module")
def default_cleaned_data():
    """Memuat dan membersihkan dataset default data/beijing.csv sekali per modul uji."""
    assert DATA_PATH.exists(), f"Dataset default tidak ditemukan di {DATA_PATH}"
    return load_and_clean_data(DATA_PATH)


@pytest.fixture(scope="module")
def default_monthly_decomposition(default_cleaned_data):
    """Menjalankan agregasi bulanan dan dekomposisi multiplikatif untuk pm2.5."""
    df_clean, _ = default_cleaned_data
    agg_df, low_cov_df, warnings_list = aggregate_time_series(
        df_clean, target_col="pm2.5", freq="Bulanan"
    )
    decomp = decompose_multiplicative(agg_df, season_length=12, target_col="pm2.5")
    return agg_df, low_cov_df, warnings_list, decomp


def test_dataset_cleaning_and_sept_2010_warning(default_cleaned_data, default_monthly_decomposition):
    """Memverifikasi jumlah baris, NA pm2.5, dan peringatan kelengkapan Sept 2010."""
    df_clean, report = default_cleaned_data
    agg_df, low_cov_df, warnings_list, _ = default_monthly_decomposition

    assert len(df_clean) == 43824
    assert report["pm25_na_count"] == 2067
    assert len(agg_df) == 60
    assert agg_df["Periode"].iloc[0] == "Jan 2010"
    assert agg_df["Periode"].iloc[-1] == "Des 2014"

    # September 2010 hanya memiliki 468 dari 720 observasi valid (< 70%)
    assert not low_cov_df.empty
    sep_2010 = low_cov_df[low_cov_df["Periode"] == "Sep 2010"]
    assert len(sep_2010) == 1
    assert int(sep_2010["observasi_valid"].iloc[0]) == 468
    assert int(sep_2010["total_observasi"].iloc[0]) == 720
    assert any("Sep 2010" in w for w in warnings_list)


def test_acceptance_cma_and_regression_coefficients(default_monthly_decomposition):
    """Memverifikasi jumlah CMA = 48 (Jul 2010 - Jun 2014) serta koefisien a dan b."""
    _, _, _, decomp = default_monthly_decomposition
    tbl = decomp["table"]
    reg = decomp["regression"]

    valid_cma = tbl[tbl["CMA"].notna()]
    assert reg["nc"] == 48
    assert len(valid_cma) == 48
    assert valid_cma["Periode"].iloc[0] == "Jul 2010"
    assert valid_cma["Periode"].iloc[-1] == "Jun 2014"
    assert reg["a"] == pytest.approx(101.704, abs=0.01)
    assert reg["b"] == pytest.approx(-0.080, abs=0.01)


def test_acceptance_seasonal_indices(default_monthly_decomposition):
    """Memverifikasi nilai SI Jan-Des dan total SI = 12."""
    _, _, _, decomp = default_monthly_decomposition
    seasonal_df = decomp["seasonal_table"]

    expected_si = {
        1: 1.181,
        2: 1.334,
        3: 0.979,
        4: 0.863,
        5: 0.798,
        6: 0.957,
        7: 0.948,
        8: 0.847,
        9: 0.901,
        10: 1.135,
        11: 1.039,
        12: 1.016,
    }
    si_map = dict(zip(seasonal_df["season_idx"], seasonal_df["SI"]))
    for bulan_idx, target_si in expected_si.items():
        assert si_map[bulan_idx] == pytest.approx(target_si, abs=0.01)

    assert float(seasonal_df["SI"].sum()) == pytest.approx(12.0, abs=0.01)


def test_acceptance_jan_2015_forecast_and_fit_metrics(default_monthly_decomposition):
    """Memverifikasi ramalan Jan 2015 (C = 1) serta MAPE dan MSE in-sample."""
    _, _, _, decomp = default_monthly_decomposition
    forecast_df = forecast_decomposition(
        decomp, horizon=12, cyclic_mode="C = 1", freq="Bulanan"
    )
    jan_2015 = forecast_df.iloc[0]

    assert jan_2015["Periode"] == "Jan 2015"
    assert jan_2015["T"] == pytest.approx(97.36, abs=0.01)
    assert jan_2015["Ramalan"] == pytest.approx(114.94, abs=0.01)

    metrics = decomp["metrics"]
    assert metrics["MAPE"] == pytest.approx(20.20, abs=0.01)
    assert metrics["MSE"] == pytest.approx(589.42, abs=0.05)


def test_excel_multidot_corruption_repair():
    """Memverifikasi perbaikan 4 nilai rusak multi-titik dari ekspor Excel pemisah ';'."""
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
    assert df_clean.loc[df_clean["No"] == 7604, "PRES"].iloc[0] == pytest.approx(1032.33, abs=0.01)
    assert df_clean.loc[df_clean["No"] == 42428, "TEMP"].iloc[0] == pytest.approx(14.67, abs=0.01)
    assert df_clean.loc[df_clean["No"] == 42429, "TEMP"].iloc[0] == pytest.approx(9.33, abs=0.01)
    # Nilai 5.555.555.555 tidak pernah masuk rentang PRES (950..1100) pada pangkat 10 mana pun -> NaN
    assert np.isnan(df_clean.loc[df_clean["No"] == 42430, "PRES"].iloc[0])


def test_negative_target_adds_advisory_warning(default_cleaned_data):
    """Memverifikasi peringatan metodologis saat target memiliki nilai nol atau negatif (mis. TEMP)."""
    df_clean, _ = default_cleaned_data
    agg_temp, _, _ = aggregate_time_series(df_clean, target_col="TEMP", freq="Bulanan")
    decomp_temp = decompose_multiplicative(agg_temp, season_length=12, target_col="TEMP")
    assert any("nol atau negatif" in w for w in decomp_temp["warnings"])
    assert np.isfinite(decomp_temp["metrics"]["MSE"])


def test_daily_decomposition_handles_nan_days(default_cleaned_data):
    """Memverifikasi dekomposisi harian (m = 7) tetap berjalan mulus meski ada hari all-NaN."""
    df_clean, _ = default_cleaned_data
    agg_daily, _, _ = aggregate_time_series(df_clean, target_col="pm2.5", freq="Harian")
    assert agg_daily["Y"].isna().sum() == 37

    decomp_daily = decompose_multiplicative(agg_daily, season_length=7, target_col="pm2.5")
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
    assert wb_d["Ringkasan"]["B6"].value == "='Tabel Dekomposisi'!J1824"


def test_holdout_and_excel_export(default_monthly_decomposition):
    """Memverifikasi uji holdout 12 periode terakhir dan ekspor file Excel multi-sheet."""
    agg_df, _, _, decomp = default_monthly_decomposition
    holdout = evaluate_holdout(
        agg_df,
        season_length=12,
        holdout_periods=12,
        cyclic_mode="C = 1",
        freq="Bulanan",
        target_col="pm2.5",
    )
    assert holdout["available"] is True
    assert holdout["train_periods"] == 48
    assert len(holdout["comparison_df"]) == 12
    assert np.isfinite(holdout["metrics"]["MSE"])
    assert np.isfinite(holdout["metrics"]["MAPE"])

    forecast_df = forecast_decomposition(decomp, horizon=12, cyclic_mode="C = 1", freq="Bulanan")
    xlsx_bytes = export_results_to_excel(
        decomp, forecast_df, holdout_result=holdout, freq="Bulanan", cyclic_mode="C = 1"
    )
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    assert "Ringkasan" in wb.sheetnames
    assert "Tabel Dekomposisi" in wb.sheetnames
    assert "Indeks Musiman" in wb.sheetnames
    assert "Evaluasi Fitted" in wb.sheetnames
    assert "Peramalan" in wb.sheetnames
    assert "Uji Holdout" in wb.sheetnames

    # Verifikasi rumus Excel manual yang bersih pada setiap sheet utama
    ws_ring = wb["Ringkasan"]
    assert ws_ring["B6"].value == 1
    assert ws_ring["B13"].value == "=(B8*B12-B9*B10)/(B8*B11-B9^2)"
    assert ws_ring["B14"].value == "=(B10-B13*B9)/B8"
    assert ws_ring["B18"].value == "=SQRT(B17)"

    ws_dec = wb["Tabel Dekomposisi"]
    assert ws_dec["D8"].value == "=AVERAGE(C2:C13)"
    assert ws_dec["E8"].value == "=(D8+D9)/2"
    assert ws_dec["F8"].value == 0
    assert ws_dec["G8"].value == "=F8^2"
    assert ws_dec["H8"].value == "=F8*E8"
    assert ws_dec["I8"].value == "=Ringkasan!$B$14+Ringkasan!$B$13*F8"
    assert ws_dec["J8"].value == "=E8/I8"
    assert ws_dec["K8"].value == "=C8/E8"
    assert ws_dec["L2"].value == "=VLOOKUP(N2,'Indeks Musiman'!$A$2:$E$13,5,FALSE)"
    assert ws_dec["M8"].value == "=C8/(I8*L8*J8)"

    ws_si = wb["Indeks Musiman"]
    assert ws_si["D2"].value == "=AVERAGEIF('Tabel Dekomposisi'!$N$2:$N$61,A2,'Tabel Dekomposisi'!$K$2:$K$61)"
    assert ws_si["E2"].value == "=D2/$D$14*Ringkasan!$B$4"

    ws_eval = wb["Evaluasi Fitted"]
    assert ws_eval["D8"].value == "='Tabel Dekomposisi'!I8*'Tabel Dekomposisi'!L8*'Tabel Dekomposisi'!J8"
    assert ws_eval["E8"].value == "=C8-D8"
    assert ws_eval["H8"].value == "=SUM($E$8:E8)"

    ws_fc = wb["Peramalan"]
    assert ws_fc["C2"].value == "=B2-7"
    assert ws_fc["F2"].value == "=Ringkasan!$B$14+Ringkasan!$B$13*C2"
    assert ws_fc["I2"].value == "=F2*G2*H2"
    assert ws_fc["J2"].value == "=I2*(1-2*Ringkasan!$B$15)"
    assert ws_fc["K2"].value == "=I2*(1+2*Ringkasan!$B$15)"

    ws_ho = wb["Uji Holdout"]
    assert ws_ho["D2"].value == "=($L$2+$L$3*(B2-7))*VLOOKUP(I2,$K$7:$L$18,2,FALSE)*$L$4"
    assert ws_ho["E2"].value == "=C2-D2"
    assert ws_ho["H14"].value == "=AVERAGE(H2:H13)"

    # Pastikan tidak ada IF(...) atau ISNUMBER(...) rumit di seluruh workbook
    for sname in wb.sheetnames:
        ws = wb[sname]
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    assert not re.search(r"(?<![A-Z])IF\(", cell.value) and "ISNUMBER(" not in cell.value, (
                        f"Ditemukan rumus kompleks di {sname}!{cell.coordinate}: {cell.value}"
                    )


def test_short_data_less_than_two_years_raises_error():
    """Memverifikasi pesan error jelas bila data bulanan kurang dari 2 tahun (24 periode)."""
    dates = pd.date_range("2013-01-01", periods=18, freq="MS")
    short_df = pd.DataFrame(
        {
            "Periode": [d.strftime("%Y-%m") for d in dates],
            "tanggal_periode": dates,
            "season_idx": dates.month,
            "season_label": dates.month.astype(str),
            "t": np.arange(1, 19),
            "Y": np.linspace(80.0, 120.0, 18),
        }
    )
    with pytest.raises(ValueError, match="kurang dari 2 tahun"):
        decompose_multiplicative(short_df, season_length=12, target_col="pm2.5")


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


def test_irregular_inspection_and_custom_csv_target_adaptation(default_monthly_decomposition):
    """Memverifikasi pemeriksaan komponen Irregular (rata-rata ~ 1) serta adaptasi kolom target CSV lain."""
    _, _, _, decomp = default_monthly_decomposition
    diag = inspect_irregular_anomalies(decomp, top_n=5)
    assert diag["mean_I"] == pytest.approx(1.0, abs=0.05)
    assert len(diag["top_deviations"]) == 5

    # Uji unggahan CSV lain dengan kolom tanggal tunggal dan dua target numerik berbeda
    dates = pd.date_range("2021-01-01", periods=36, freq="MS")
    lines = ["tanggal,Penjualan,Pengunjung,Kota"]
    for i, dt in enumerate(dates):
        lines.append(f"{dt.strftime('%Y-%m-%d')},{100 + i * 2.5:.1f},{500 + (i % 12) * 15},Sumenep")
    custom_bytes = "\n".join(lines).encode("utf-8")

    df_custom, rep_custom = load_and_clean_data(custom_bytes)
    assert rep_custom["available_targets"] == ["Penjualan", "Pengunjung"]

    agg_c, _, _ = aggregate_time_series(df_custom, target_col="Pengunjung", freq="Bulanan")
    decomp_c = decompose_multiplicative(agg_c, season_length=12, target_col="Pengunjung")
    fc_c = forecast_decomposition(decomp_c, horizon=3, cyclic_mode="C = 1", freq="Bulanan")
    assert fc_c.iloc[0]["Periode"] == "Jan 2024"
    assert np.all(np.isfinite(fc_c["Ramalan"]))

    # Uji unggahan CSV berformat Indonesia (tahun;bulan;omzet dengan desimal koma)
    lines_id = ["tahun;bulan;omzet"]
    for i, dt in enumerate(dates):
        omzet = f"{150.5 + i:.2f}".replace(".", ",")
        lines_id.append(f"{dt.year};{dt.month};{omzet}")
    df_id, rep_id = load_and_clean_data("\n".join(lines_id).encode("utf-8"))
    assert rep_id["separator_detected"] == ";"
    assert rep_id["available_targets"] == ["omzet"]
    assert "original_columns" in rep_id
    agg_id, _, _ = aggregate_time_series(df_id, target_col="omzet", freq="Bulanan")
    assert len(agg_id) == 36

    # Uji format dd/mm/yyyy + angka ribuan Indonesia 1.250.000 pada kolom kustom
    csv_id_fmt = "Tanggal;Pengunjung\n01/01/2020;1.250.000\n01/02/2020;1.300.000\n15/03/2020;1.450.000\n"
    df_fmt, rep_fmt = load_and_clean_data(csv_id_fmt.encode("utf-8"))
    assert rep_fmt["available_targets"] == ["Pengunjung"]
    assert df_fmt["tanggal"].iloc[1] == pd.Timestamp("2020-02-01")
    assert df_fmt["Pengunjung"].iloc[0] == pytest.approx(1250000.0)
