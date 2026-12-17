"""Core pure-Python analytics engine for TOPAS-nBio DBSCAN and Step-by-Step .phsp files.

Scientific Integrity Notes:
- Preserves exact legacy totals (Single/Double/Complex strand breaks, DSB/SSB breakdown
  counts and percentages, SSB/DSB ratio) to machine precision (< 1e-12).
- Adds physically rigorous intensive yields (`DSB/Gy/Gbp_Mean`, `DSB/Gy/Gbp_DoseWeighted`,
  `SSB/Gy/Gbp_Mean`, `SSB/Gy/Gbp_DoseWeighted`) alongside the legacy summed columns
  (`DSB/Gy/Gbp_LegacySum`, `SSB/Gy/Gbp_LegacySum`), preventing silent alteration while
  correcting the extensive-vs-intensive aggregation ambiguity.
- Extracts weighted cluster statistics (`Weighted Mean Cluster Size`, `Max Cluster Size`)
  from DBSCAN phase-space columns previously discarded.
"""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

from topas_nbio_analyzer.schemas import DBSCAN_COLUMNS, STEP_BY_STEP_COLUMNS

logger = logging.getLogger(__name__)


def _read_whitespace_phsp(file_path: str | Path, columns: tuple[str, ...]) -> pd.DataFrame:
    """Read an ASCII whitespace-delimited TOPAS-nBio .phsp file (Pandas 2 & 3 compatible)."""
    path = Path(file_path)
    if not path.is_file():
        raise FileNotFoundError(f"Phase-space file not found: {path}")
    if path.stat().st_size == 0:
        return pd.DataFrame(columns=list(columns))

    df = pd.read_csv(
        path,
        sep=r"\s+",
        header=None,
        names=list(columns),
        comment="#",
        engine="c",
    )
    for col in columns:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    return df.dropna(how="all")


def read_dbscan_phsp(file_path: str | Path) -> pd.DataFrame:
    """Load a 6-column TOPAS-nBio DBSCAN .phsp file."""
    return _read_whitespace_phsp(file_path, DBSCAN_COLUMNS)


def read_step_by_step_phsp(file_path: str | Path) -> pd.DataFrame:
    """Load a 33-column TOPAS-nBio Step-by-Step .phsp file."""
    return _read_whitespace_phsp(file_path, STEP_BY_STEP_COLUMNS)


def analyze_dbscan_file(file_path: str | Path) -> dict[str, Any]:
    """Compute strand break sums, ratios, and weighted cluster metrics for one DBSCAN .phsp file."""
    path = Path(file_path)
    df = read_dbscan_phsp(path)

    n_events = int(len(df))
    ssb = float(df["Single_strand_breaks"].sum()) if n_events else 0.0
    dsb = float(df["Double_strand_breaks"].sum()) if n_events else 0.0
    csb = float(df["Complex_strand_breaks"].sum()) if n_events else 0.0

    weights = df["Cluster_size_weights"].to_numpy(dtype=np.float64) if n_events else np.array([])
    sizes = df["Cluster_sizes"].to_numpy(dtype=np.float64) if n_events else np.array([])
    valid_c = np.isfinite(weights) & np.isfinite(sizes) & (weights > 0.0)
    if np.any(valid_c):
        w_sum = float(np.sum(weights[valid_c]))
        weighted_cluster = float(np.sum(sizes[valid_c] * weights[valid_c]) / w_sum)
        max_cluster = float(np.max(sizes[valid_c]))
    else:
        weighted_cluster = float("nan")
        max_cluster = float("nan")

    return {
        "File Name": path.name,
        "Events": n_events,
        "Single Strand Breaks": ssb,
        "Double Strand Breaks": dsb,
        "Complex Strand Breaks": csb,
        "SSB/DSB Ratio": (ssb / dsb) if dsb > 0.0 else float("nan"),
        "Weighted Mean Cluster Size": weighted_cluster,
        "Max Cluster Size": max_cluster,
    }


def analyze_dbscan_directory(folder_path: str | Path) -> pd.DataFrame:
    """Batch-analyze all sorted .phsp files in a directory using the DBSCAN schema."""
    folder = Path(folder_path)
    if not folder.is_dir():
        raise FileNotFoundError(f"Directory not found: {folder}")

    records: list[dict[str, Any]] = []
    for phsp in sorted(folder.glob("*.phsp")):
        try:
            records.append(analyze_dbscan_file(phsp))
        except Exception as exc:
            logger.warning("Skipping DBSCAN file %s: %s", phsp.name, exc)

    cols = [
        "File Name",
        "Events",
        "Single Strand Breaks",
        "Double Strand Breaks",
        "Complex Strand Breaks",
        "SSB/DSB Ratio",
        "Weighted Mean Cluster Size",
        "Max Cluster Size",
    ]
    return pd.DataFrame(records, columns=cols) if not records else pd.DataFrame(records)


def _estimate_dose_weighted_yield(
    counts: pd.Series, dose_gy: pd.Series, per_event_yield: pd.Series
) -> float:
    """Estimate cohort dose-weighted yield (breaks/Gy/Gbp) from event counts and doses.

    Infers effective genome length ``G_Gbp = median(counts / (dose * yield))`` across events
    with strictly positive counts, dose, and yield, then computes ``sum(counts) / (sum(dose) * G_Gbp)``.
    """
    c = counts.to_numpy(dtype=np.float64)
    d = dose_gy.to_numpy(dtype=np.float64)
    y = per_event_yield.to_numpy(dtype=np.float64)
    total_d = float(np.nansum(d))
    if total_d <= 0.0:
        return float("nan")
    mask = np.isfinite(c) & np.isfinite(d) & np.isfinite(y) & (c > 0.0) & (d > 0.0) & (y > 0.0)
    if not np.any(mask):
        return float("nan")
    g_gbp = float(np.median(c[mask] / (d[mask] * y[mask])))
    if g_gbp <= 0.0:
        return float("nan")
    return float(np.nansum(c) / (total_d * g_gbp))


def analyze_step_by_step_file(file_path: str | Path) -> dict[str, Any]:
    """Compute DSB/SSB counts, mechanistic percentages, and rigorous yields for one Step-by-Step .phsp."""
    path = Path(file_path)
    df = read_step_by_step_phsp(path)
    n_events = int(len(df))

    if n_events == 0:
        return {
            "File": path.name,
            "Events": 0,
            "total_dose": 0.0,
            "Number_DSBs": 0.0,
            "Number_DSBs_Direct": 0.0,
            "Number_DSBs_Indirect": 0.0,
            "Number_DSBs_Hybrid": 0.0,
            "Number_SSBs": 0.0,
            "Number_SSBs_Direct": 0.0,
            "Number_SSBs_QuasiDirect": 0.0,
            "Number_SSBs_Indirect": 0.0,
            "Percentage_DSBs_Direct": 0.0,
            "Percentage_DSBs_Indirect": 0.0,
            "Percentage_DSBs_Hybrid": 0.0,
            "Percentage_SSBs_Direct": 0.0,
            "Percentage_SSBs_QuasiDirect": 0.0,
            "Percentage_SSBs_Indirect": 0.0,
            "DSB/Gy/Gbp_Mean": float("nan"),
            "DSB/Gy/Gbp_DoseWeighted": float("nan"),
            "SSB/Gy/Gbp_Mean": float("nan"),
            "SSB/Gy/Gbp_DoseWeighted": float("nan"),
            "DSB/Gy/Gbp_LegacySum": 0.0,
            "SSB/Gy/Gbp_LegacySum": 0.0,
            "SSB/DSBs Ratio": 0.0,
        }

    total_dose = float(df["Dose_per_event_Gy"].sum())
    total_dsbs = float(df["DSBs"].sum())
    total_ssbs = float(df["SSBs"].sum())

    dsb_dir = float(df["DSBs_Direct"].sum())
    dsb_ind = float(df["DSBs_Indirect"].sum())
    dsb_hyb = float(df["DSBs_Hybrid"].sum())

    ssb_dir = float(df["SSBs_Direct"].sum())
    ssb_qd = float(df["SSBs_QuasiDirect"].sum())
    ssb_ind = float(df["SSBs_Indirect"].sum())

    ssb_dsb_ratio = (total_ssbs / total_dsbs) if total_dsbs != 0.0 else 0.0
    pct_dsb_dir = (dsb_dir / total_dsbs * 100.0) if total_dsbs != 0.0 else 0.0
    pct_dsb_ind = (dsb_ind / total_dsbs * 100.0) if total_dsbs != 0.0 else 0.0
    pct_dsb_hyb = (dsb_hyb / total_dsbs * 100.0) if total_dsbs != 0.0 else 0.0

    pct_ssb_dir = (ssb_dir / total_ssbs * 100.0) if total_ssbs != 0.0 else 0.0
    pct_ssb_qd = (ssb_qd / total_ssbs * 100.0) if total_ssbs != 0.0 else 0.0
    pct_ssb_ind = (ssb_ind / total_ssbs * 100.0) if total_ssbs != 0.0 else 0.0

    return {
        "File": path.name,
        "Events": n_events,
        "total_dose": total_dose,
        "Number_DSBs": total_dsbs,
        "Number_DSBs_Direct": dsb_dir,
        "Number_DSBs_Indirect": dsb_ind,
        "Number_DSBs_Hybrid": dsb_hyb,
        "Number_SSBs": total_ssbs,
        "Number_SSBs_Direct": ssb_dir,
        "Number_SSBs_QuasiDirect": ssb_qd,
        "Number_SSBs_Indirect": ssb_ind,
        "Percentage_DSBs_Direct": pct_dsb_dir,
        "Percentage_DSBs_Indirect": pct_dsb_ind,
        "Percentage_DSBs_Hybrid": pct_dsb_hyb,
        "Percentage_SSBs_Direct": pct_ssb_dir,
        "Percentage_SSBs_QuasiDirect": pct_ssb_qd,
        "Percentage_SSBs_Indirect": pct_ssb_ind,
        "DSB/Gy/Gbp_Mean": float(df["DSB/Gy/Gbp"].mean()),
        "DSB/Gy/Gbp_DoseWeighted": _estimate_dose_weighted_yield(
            df["DSBs"], df["Dose_per_event_Gy"], df["DSB/Gy/Gbp"]
        ),
        "SSB/Gy/Gbp_Mean": float(df["SSB/Gy/Gbp"].mean()),
        "SSB/Gy/Gbp_DoseWeighted": _estimate_dose_weighted_yield(
            df["SSBs"], df["Dose_per_event_Gy"], df["SSB/Gy/Gbp"]
        ),
        "DSB/Gy/Gbp_LegacySum": float(df["DSB/Gy/Gbp"].sum()),
        "SSB/Gy/Gbp_LegacySum": float(df["SSB/Gy/Gbp"].sum()),
        "SSB/DSBs Ratio": ssb_dsb_ratio,
    }


def analyze_step_by_step_directory(folder_path: str | Path) -> pd.DataFrame:
    """Batch-analyze all sorted .phsp files in a directory using the Step-by-Step schema."""
    folder = Path(folder_path)
    if not folder.is_dir():
        raise FileNotFoundError(f"Directory not found: {folder}")

    records: list[dict[str, Any]] = []
    for phsp in sorted(folder.glob("*.phsp")):
        try:
            records.append(analyze_step_by_step_file(phsp))
        except Exception as exc:
            logger.warning("Skipping Step-by-Step file %s: %s", phsp.name, exc)

    cols = [
        "File",
        "Events",
        "total_dose",
        "Number_DSBs",
        "Number_DSBs_Direct",
        "Number_DSBs_Indirect",
        "Number_DSBs_Hybrid",
        "Number_SSBs",
        "Number_SSBs_Direct",
        "Number_SSBs_QuasiDirect",
        "Number_SSBs_Indirect",
        "Percentage_DSBs_Direct",
        "Percentage_DSBs_Indirect",
        "Percentage_DSBs_Hybrid",
        "Percentage_SSBs_Direct",
        "Percentage_SSBs_QuasiDirect",
        "Percentage_SSBs_Indirect",
        "DSB/Gy/Gbp_Mean",
        "DSB/Gy/Gbp_DoseWeighted",
        "SSB/Gy/Gbp_Mean",
        "SSB/Gy/Gbp_DoseWeighted",
        "DSB/Gy/Gbp_LegacySum",
        "SSB/Gy/Gbp_LegacySum",
        "SSB/DSBs Ratio",
    ]
    return pd.DataFrame(records, columns=cols) if not records else pd.DataFrame(records)
