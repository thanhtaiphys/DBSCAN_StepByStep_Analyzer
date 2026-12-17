"""Batch ingestion benchmark for TOPAS-nBio DBSCAN and Step-by-Step .phsp files."""

from __future__ import annotations

import json
import tempfile
import time
from pathlib import Path

import numpy as np

from topas_nbio_analyzer.analyzers import analyze_dbscan_file, analyze_step_by_step_file


def run_benchmark(event_counts: tuple[int, ...] = (5_000, 25_000, 100_000)) -> list[dict[str, float | int]]:
    rng = np.random.default_rng(2026)
    results: list[dict[str, float | int]] = []

    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td)
        for n in event_counts:
            # DBSCAN 6-col synthetic .phsp
            db_fp = tmp / f"dbscan_{n}.phsp"
            arr_db = np.column_stack(
                [
                    np.arange(1, n + 1),
                    rng.poisson(20, size=n),
                    rng.poisson(2, size=n),
                    rng.poisson(0.5, size=n),
                    np.maximum(1, rng.poisson(3, size=n)),
                    rng.uniform(0.5, 2.0, size=n),
                ]
            )
            np.savetxt(db_fp, arr_db, fmt="%d %d %d %d %d %.3f")

            t0 = time.perf_counter()
            rec_db = analyze_dbscan_file(db_fp)
            t_db_ms = (time.perf_counter() - t0) * 1000.0

            # Step-by-Step 33-col synthetic .phsp (1/5 size to keep temp fast)
            n_sbs = max(1000, n // 5)
            sbs_fp = tmp / f"sbs_{n_sbs}.phsp"
            arr_sbs = np.zeros((n_sbs, 33), dtype=np.float64)
            dose = rng.uniform(0.05, 0.25, size=n_sbs)
            dsbs = np.maximum(1, rng.poisson(5, size=n_sbs))
            arr_sbs[:, 1] = dose
            arr_sbs[:, 2] = dsbs / (dose * 6.0)
            arr_sbs[:, 3] = (dsbs * 12.0) / (dose * 6.0)
            arr_sbs[:, 9] = dsbs
            arr_sbs[:, 10] = np.round(dsbs * 0.4)
            arr_sbs[:, 11] = np.round(dsbs * 0.4)
            arr_sbs[:, 12] = np.maximum(0, dsbs - arr_sbs[:, 10] - arr_sbs[:, 11])
            arr_sbs[:, 16] = dsbs * 12.0
            arr_sbs[:, 17] = np.round(dsbs * 3.0)
            arr_sbs[:, 18] = np.round(dsbs * 2.0)
            arr_sbs[:, 19] = np.maximum(0, arr_sbs[:, 16] - arr_sbs[:, 17] - arr_sbs[:, 18])
            np.savetxt(sbs_fp, arr_sbs, fmt="%.5g")

            t1 = time.perf_counter()
            rec_sbs = analyze_step_by_step_file(sbs_fp)
            t_sbs_ms = (time.perf_counter() - t1) * 1000.0

            results.append(
                {
                    "dbscan_events": rec_db["Events"],
                    "dbscan_ms": round(t_db_ms, 2),
                    "dbscan_events_per_sec": round(n / max(t_db_ms / 1000.0, 1e-6), 0),
                    "sbs_events": rec_sbs["Events"],
                    "sbs_ms": round(t_sbs_ms, 2),
                    "sbs_events_per_sec": round(n_sbs / max(t_sbs_ms / 1000.0, 1e-6), 0),
                }
            )
    return results


if __name__ == "__main__":
    print(json.dumps(run_benchmark(), indent=2))
