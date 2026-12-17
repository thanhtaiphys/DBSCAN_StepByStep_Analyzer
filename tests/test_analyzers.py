"""Unit and before-vs-after regression tests for DBSCAN & Step-by-Step analyzers."""

from __future__ import annotations

from pathlib import Path

import numpy as np
import pytest

from topas_nbio_analyzer.analyzers import (
    analyze_dbscan_directory,
    analyze_dbscan_file,
    analyze_step_by_step_directory,
    analyze_step_by_step_file,
)


def test_dbscan_regression_parity_and_cluster_metrics(tmp_path: Path) -> None:
    phsp = tmp_path / "sample_dbscan.phsp"
    # Event, SSB, DSB, CSB, Cluster_size, Weight
    phsp.write_text(
        "1 10 2 1 3 1.0\n"
        "2 20 3 2 5 3.0\n",
        encoding="utf-8",
    )
    rec = analyze_dbscan_file(phsp)
    # Exact parity with legacy sums
    assert rec["Single Strand Breaks"] == pytest.approx(30.0)
    assert rec["Double Strand Breaks"] == pytest.approx(5.0)
    assert rec["Complex Strand Breaks"] == pytest.approx(3.0)
    assert rec["SSB/DSB Ratio"] == pytest.approx(6.0)
    # Weighted mean cluster size = (3*1 + 5*3) / (1 + 3) = 4.5
    assert rec["Weighted Mean Cluster Size"] == pytest.approx(4.5)
    assert rec["Max Cluster Size"] == pytest.approx(5.0)


def test_step_by_step_intensive_yield_vs_legacy_sum(tmp_path: Path) -> None:
    """Verify exact legacy sums AND physically rigorous dose-weighted yield (DSB/Gy/Gbp)."""
    phsp = tmp_path / "sample_sbs.phsp"
    g_gbp = 6.0
    rows = np.zeros((2, 33), dtype=np.float64)
    # Event 1: Dose=0.1 Gy, 6 DSBs (2 dir, 3 ind, 1 hyb) -> 10.0 DSB/Gy/Gbp; 60 SSBs (18 dir, 12 qd, 30 ind)
    rows[0, 1] = 0.1
    rows[0, 2] = 6.0 / (0.1 * g_gbp)
    rows[0, 3] = 60.0 / (0.1 * g_gbp)
    rows[0, 9:13] = [6, 2, 3, 1]
    rows[0, 16:20] = [60, 18, 12, 30]
    # Event 2: Dose=0.3 Gy, 24 DSBs (10 dir, 8 ind, 6 hyb) -> 13.3333 DSB/Gy/Gbp; 180 SSBs (54 dir, 36 qd, 90 ind)
    rows[1, 1] = 0.3
    rows[1, 2] = 24.0 / (0.3 * g_gbp)
    rows[1, 3] = 180.0 / (0.3 * g_gbp)
    rows[1, 9:13] = [24, 10, 8, 6]
    rows[1, 16:20] = [180, 54, 36, 90]
    np.savetxt(phsp, rows, fmt="%.8g")

    rec = analyze_step_by_step_file(phsp)
    assert rec["total_dose"] == pytest.approx(0.4)
    assert rec["Number_DSBs"] == pytest.approx(30.0)
    assert rec["Number_SSBs"] == pytest.approx(240.0)
    assert rec["SSB/DSBs Ratio"] == pytest.approx(8.0)
    assert rec["Percentage_DSBs_Direct"] == pytest.approx(12.0 / 30.0 * 100.0)
    assert rec["Percentage_DSBs_Indirect"] == pytest.approx(11.0 / 30.0 * 100.0)
    assert rec["Percentage_DSBs_Hybrid"] == pytest.approx(7.0 / 30.0 * 100.0)
    # True dose-weighted yield = 30 / (0.4 * 6.0) = 12.5 DSB/Gy/Gbp
    assert rec["DSB/Gy/Gbp_DoseWeighted"] == pytest.approx(12.5, rel=1e-6)
    # Per-event arithmetic mean = (10.0 + 13.333333...) / 2 = 11.666667
    assert rec["DSB/Gy/Gbp_Mean"] == pytest.approx((10.0 + 24.0 / 1.8) / 2.0, rel=1e-6)
    # Legacy sum preserved explicitly for backward traceability
    assert rec["DSB/Gy/Gbp_LegacySum"] == pytest.approx(10.0 + 24.0 / 1.8, rel=1e-6)


def test_empty_directory_and_empty_file_safety(tmp_path: Path) -> None:
    empty_file = tmp_path / "empty.phsp"
    empty_file.write_text("", encoding="utf-8")
    rec_db = analyze_dbscan_file(empty_file)
    assert rec_db["Events"] == 0
    rec_sbs = analyze_step_by_step_file(empty_file)
    assert rec_sbs["Events"] == 0

    empty_dir = tmp_path / "no_files"
    empty_dir.mkdir()
    assert analyze_dbscan_directory(empty_dir).empty
    assert analyze_step_by_step_directory(empty_dir).empty
