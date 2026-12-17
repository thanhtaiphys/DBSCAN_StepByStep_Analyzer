"""Publication-grade 300 DPI plots for TOPAS-nBio DBSCAN and Step-by-Step DNA damage results."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import matplotlib.pyplot as plt
import numpy as np

OKABE_ITO = ("#0072B2", "#D55E00", "#009E73", "#CC79A7", "#E69F00")


def _save_fig(fig: plt.Figure, output_path: str | Path, dpi: int = 300) -> Path:
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    suffix = out.suffix.lower()
    meta: dict[str, str] | None = None
    if suffix == ".png":
        meta = {"Author": "Thanh Tai Duong", "Software": "topas-nbio-analyzer"}
    elif suffix == ".pdf":
        meta = {"Author": "Thanh Tai Duong", "Creator": "Thanh Tai Duong"}
    fig.savefig(out, dpi=dpi, bbox_inches="tight", metadata=meta)
    plt.close(fig)
    return out


def plot_dbscan_summary(
    record: dict[str, Any],
    output_path: str | Path,
    *,
    dpi: int = 300,
) -> Path:
    """Create a clean colorblind-safe bar chart of DBSCAN DNA strand break counts."""
    labels = ["Single Strand\nBreaks (SSB)", "Double Strand\nBreaks (DSB)", "Complex Strand\nBreaks (CSB)"]
    values = [
        float(record.get("Single Strand Breaks", 0.0)),
        float(record.get("Double Strand Breaks", 0.0)),
        float(record.get("Complex Strand Breaks", 0.0)),
    ]

    fig, ax = plt.subplots(figsize=(8.2, 5.4), layout="constrained")
    bars = ax.bar(labels, values, color=OKABE_ITO[:3], edgecolor="#1e293b", linewidth=0.8, width=0.56)

    for bar, val in zip(bars, values, strict=True):
        ax.text(
            bar.get_x() + bar.get_width() / 2.0,
            bar.get_height(),
            f"{val:,.0f}",
            ha="center",
            va="bottom",
            fontsize=10.5,
            fontweight="semibold",
            color="#0f172a",
        )

    ax.set_ylabel("Total Strand Breaks (Counts)", fontsize=11, fontweight="semibold")
    ax.set_title(
        f"TOPAS-nBio DBSCAN Strand Break Summary — {record.get('File Name', '')}",
        fontsize=12.5,
        fontweight="bold",
        pad=12,
    )
    ax.grid(True, axis="y", linestyle="--", linewidth=0.5, alpha=0.55)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    return _save_fig(fig, output_path, dpi=dpi)


def plot_step_by_step_breakdown(
    record: dict[str, Any],
    output_path: str | Path,
    *,
    dpi: int = 300,
) -> Path | None:
    """Create a 2-panel publication donut chart of DSB and SSB mechanistic pathways."""
    dsb_sizes = [
        float(record.get("Percentage_DSBs_Direct", 0.0)),
        float(record.get("Percentage_DSBs_Indirect", 0.0)),
        float(record.get("Percentage_DSBs_Hybrid", 0.0)),
    ]
    ssb_sizes = [
        float(record.get("Percentage_SSBs_Direct", 0.0)),
        float(record.get("Percentage_SSBs_QuasiDirect", 0.0)),
        float(record.get("Percentage_SSBs_Indirect", 0.0)),
    ]

    if (
        any(np.isnan(dsb_sizes))
        or sum(dsb_sizes) <= 0.0
        or any(np.isnan(ssb_sizes))
        or sum(ssb_sizes) <= 0.0
    ):
        return None

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.2, 5.4), layout="constrained")
    wedge_kw = {"width": 0.44, "edgecolor": "#ffffff", "linewidth": 1.6}

    ax1.pie(
        dsb_sizes,
        labels=["Direct", "Indirect", "Hybrid"],
        colors=[OKABE_ITO[0], OKABE_ITO[2], OKABE_ITO[1]],
        autopct="%1.1f%%",
        pctdistance=0.77,
        startangle=140,
        wedgeprops=wedge_kw,
    )
    ax1.set_title(
        f"DSB Mechanisms (N = {record.get('Number_DSBs', 0):,.0f})",
        fontsize=11.5,
        fontweight="bold",
    )

    ax2.pie(
        ssb_sizes,
        labels=["Direct", "Quasi-Direct", "Indirect"],
        colors=[OKABE_ITO[0], OKABE_ITO[4], OKABE_ITO[2]],
        autopct="%1.1f%%",
        pctdistance=0.77,
        startangle=140,
        wedgeprops=wedge_kw,
    )
    ax2.set_title(
        f"SSB Mechanisms (N = {record.get('Number_SSBs', 0):,.0f})",
        fontsize=11.5,
        fontweight="bold",
    )

    fig.suptitle(
        f"TOPAS-nBio Step-by-Step DNA Damage Pathways — {record.get('File', '')}",
        fontsize=13,
        fontweight="bold",
    )
    return _save_fig(fig, output_path, dpi=dpi)
