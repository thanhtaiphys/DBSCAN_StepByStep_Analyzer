"""Unified CLI (`topas-nbio-analyze`) for batch DBSCAN, Step-by-Step, synthetic demo, and GUI."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

import numpy as np

from topas_nbio_analyzer.analyzers import analyze_dbscan_directory, analyze_step_by_step_directory
from topas_nbio_analyzer.excel_export import export_summary_workbook
from topas_nbio_analyzer.plotting import plot_dbscan_summary, plot_step_by_step_breakdown


def run_synthetic_demo(output_dir: Path, seed: int = 2026) -> dict[str, str]:
    """Generate synthetic TOPAS-nBio DBSCAN and Step-by-Step .phsp files and run full pipelines."""
    rng = np.random.default_rng(seed)
    output_dir.mkdir(parents=True, exist_ok=True)
    dbscan_dir = output_dir / "synthetic_dbscan_phsp"
    sbs_dir = output_dir / "synthetic_sbs_phsp"
    dbscan_dir.mkdir(exist_ok=True)
    sbs_dir.mkdir(exist_ok=True)

    # 1. Synthetic DBSCAN .phsp (2 radionuclides: Lu-177 beta vs Ac-225 alpha illustrative scale)
    for label, ssb_lam, dsb_lam, csb_lam, cl_mean in (
        ("Lu177_DBSCAN_demo.phsp", 18, 1.4, 0.3, 2.2),
        ("Ac225_DBSCAN_demo.phsp", 42, 7.5, 3.8, 5.6),
    ):
        n_ev = 200
        ev = np.arange(1, n_ev + 1)
        ssb = rng.poisson(ssb_lam, size=n_ev)
        dsb = rng.poisson(dsb_lam, size=n_ev)
        csb = rng.poisson(csb_lam, size=n_ev)
        csize = np.maximum(1, rng.poisson(cl_mean, size=n_ev))
        cweight = rng.uniform(0.5, 2.0, size=n_ev)
        arr = np.column_stack([ev, ssb, dsb, csb, csize, cweight])
        np.savetxt(dbscan_dir / label, arr, fmt="%d %d %d %d %d %.4f")

    # 2. Synthetic Step-by-Step .phsp (33 columns, genome G = 6.0 Gbp)
    g_gbp = 6.0
    for label, dsb_per_gy_gbp, direct_frac in (
        ("Lu177_StepByStep_demo.phsp", 5.8, 0.34),
        ("Ac225_StepByStep_demo.phsp", 18.5, 0.56),
    ):
        n_ev = 150
        rows = np.zeros((n_ev, 33), dtype=np.float64)
        dose = rng.uniform(0.05, 0.25, size=n_ev)
        energy = dose * 1.0e-12
        dsbs = np.maximum(1, rng.poisson(dose * g_gbp * dsb_per_gy_gbp))
        dsb_dir = np.round(dsbs * direct_frac)
        dsb_hyb = np.round(dsbs * 0.22)
        dsb_ind = np.maximum(0.0, dsbs - dsb_dir - dsb_hyb)

        ssbs = np.maximum(2, rng.poisson(dsbs * 14.0))
        ssb_dir = np.round(ssbs * 0.28)
        ssb_qd = np.round(ssbs * 0.14)
        ssb_ind = np.maximum(0.0, ssbs - ssb_dir - ssb_qd)

        rows[:, 0] = energy
        rows[:, 1] = dose
        rows[:, 2] = dsbs / (dose * g_gbp)  # DSB/Gy/Gbp
        rows[:, 3] = ssbs / (dose * g_gbp)  # SSB/Gy/Gbp
        rows[:, 9] = dsbs
        rows[:, 10] = dsb_dir
        rows[:, 11] = dsb_ind
        rows[:, 12] = dsb_hyb
        rows[:, 16] = ssbs
        rows[:, 17] = ssb_dir
        rows[:, 18] = ssb_qd
        rows[:, 19] = ssb_ind
        np.savetxt(sbs_dir / label, rows, fmt="%.6g")

    db_df = analyze_dbscan_directory(dbscan_dir)
    db_charts = {
        Path(str(r["File Name"])).stem: plot_dbscan_summary(
            r, output_dir / "charts" / f"{Path(str(r['File Name'])).stem}.png"
        )
        for r in db_df.to_dict(orient="records")
    }
    db_xlsx = export_summary_workbook(db_df, output_dir / "demo_dbscan_summary.xlsx", chart_paths=db_charts)

    sbs_df = analyze_step_by_step_directory(sbs_dir)
    sbs_charts: dict[str, Path] = {}
    for r in sbs_df.to_dict(orient="records"):
        stem = Path(str(r["File"])).stem
        fig_p = plot_step_by_step_breakdown(r, output_dir / "charts" / f"{stem}_pathways.png")
        if fig_p is not None:
            sbs_charts[stem] = fig_p
    sbs_xlsx = export_summary_workbook(
        sbs_df, output_dir / "demo_step_by_step_summary.xlsx", chart_paths=sbs_charts
    )

    return {
        "dbscan_xlsx": str(db_xlsx),
        "step_by_step_xlsx": str(sbs_xlsx),
        "dbscan_files": str(len(db_df)),
        "step_by_step_files": str(len(sbs_df)),
        "sample_dbscan_chart": str(next(iter(db_charts.values()))),
        "sample_sbs_chart": str(next(iter(sbs_charts.values()))),
    }


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="topas-nbio-analyze",
        description="TOPAS-nBio DBSCAN and Step-by-Step DNA damage .phsp analyzer.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_db = sub.add_parser("dbscan", help="Batch-analyze a directory of 6-column DBSCAN .phsp files.")
    p_db.add_argument("--input-dir", required=True, type=Path)
    p_db.add_argument("--output-xlsx", default=Path("outputs/dbscan_summary.xlsx"), type=Path)

    p_sbs = sub.add_parser("step-by-step", help="Batch-analyze a directory of 33-column Step-by-Step .phsp files.")
    p_sbs.add_argument("--input-dir", required=True, type=Path)
    p_sbs.add_argument("--output-xlsx", default=Path("outputs/step_by_step_summary.xlsx"), type=Path)

    p_demo = sub.add_parser("demo", help="Run a self-contained synthetic TOPAS-nBio demo.")
    p_demo.add_argument("--output-dir", default=Path("outputs/demo_topas_nbio"), type=Path)

    sub.add_parser("gui", help="Launch the interactive Tkinter desktop GUI.")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.command == "demo":
        print(json.dumps(run_synthetic_demo(args.output_dir), indent=2))
        return 0

    if args.command == "gui":
        from topas_nbio_analyzer.gui import launch_gui

        launch_gui()
        return 0

    if args.command == "dbscan":
        df = analyze_dbscan_directory(args.input_dir)
        charts_dir = args.output_xlsx.parent / f"{args.output_xlsx.stem}_charts"
        charts = {
            Path(str(r["File Name"])).stem: plot_dbscan_summary(
                r, charts_dir / f"{Path(str(r['File Name'])).stem}.png"
            )
            for r in df.to_dict(orient="records")
        }
        out = export_summary_workbook(df, args.output_xlsx, chart_paths=charts)
        print(f"[topas-nbio-analyze] DBSCAN summary ({len(df)} files) -> {out}")
        return 0

    if args.command == "step-by-step":
        df = analyze_step_by_step_directory(args.input_dir)
        charts_dir = args.output_xlsx.parent / f"{args.output_xlsx.stem}_charts"
        charts = {}
        for r in df.to_dict(orient="records"):
            stem = Path(str(r["File"])).stem
            fig_p = plot_step_by_step_breakdown(r, charts_dir / f"{stem}_pathways.png")
            if fig_p is not None:
                charts[stem] = fig_p
        out = export_summary_workbook(df, args.output_xlsx, chart_paths=charts)
        print(f"[topas-nbio-analyze] Step-by-Step summary ({len(df)} files) -> {out}")
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
