# Scientific & Software Integrity Audit Notes (`v2.0.0`)

This audit record documents the scientific, compatibility, and hygiene improvements implemented in `DBSCAN_StepByStep_Analyzer` (`topas-nbio-analyzer` v2.0.0) while preserving full retrospective traceability against `backup/original-pre-vmpri-2026-12-17`.

---

## 1. Intensive vs. Extensive Aggregation of `DSB/Gy/Gbp` and `SSB/Gy/Gbp`

- **Original 2024 scripts (`GUI_DBS_StepByStep.py` lines 182–183):**
  Computed `df["DSB/Gy/Gbp"].sum()` and `df["SSB/Gy/Gbp"].sum()`. Because each row in a TOPAS-nBio Step-by-Step `.phsp` file represents one history/event, `DSB/Gy/Gbp` is an **intensive** yield (breaks per Gy per Gbp), NOT an extensive count. Summing per-event yields across $N$ histories scales the result by $N$.
- **Resolution in `v2.0.0` (Zero Silent Overwrite):**
  - Added physically rigorous **per-event mean** (`DSB/Gy/Gbp_Mean`, `SSB/Gy/Gbp_Mean`) and **cohort dose-weighted yield** (`DSB/Gy/Gbp_DoseWeighted`, `SSB/Gy/Gbp_DoseWeighted`), computed as $\sum \text{DSB}_i / (\sum D_i \cdot G_{\text{Gbp}})$ with effective genome size $G_{\text{Gbp}}$ inferred robustly from the event-level ratio.
  - Preserved legacy summed totals explicitly as `DSB/Gy/Gbp_LegacySum` and `SSB/Gy/Gbp_LegacySum` for exact backward auditability.

## 2. DBSCAN Cluster Size Statistics

- Original scripts loaded `Cluster_sizes` and `Cluster_size_weights` from 6-column DBSCAN `.phsp` files but discarded them.
- `analyze_dbscan_file` now reports `Weighted Mean Cluster Size` ($\sum s_i w_i / \sum w_i$) and `Max Cluster Size` alongside exact legacy SSB/DSB/CSB sums and `SSB/DSB Ratio`.

## 3. Modern Library Compatibility & Hygiene Fixes

- **Pillow ≥ 10:** Replaced removed `Image.ANTIALIAS` with `Image.Resampling.LANCZOS`.
- **Pandas ≥ 2.2 / 3.0:** Replaced deprecated/removed `delim_whitespace=True` with `sep=r"\s+"`.
- **GUI Decoupling:** Removed top-level `root = Tk(); root.mainloop()` execution on import so analytics run cleanly in headless batch CLI, notebooks, and CI.
- **Excel Safety & Clean Metadata:** Fixed worksheet name collisions and forbidden characters (`<= 31` chars sanitized uniquely), separated generated charts from raw `.phsp` folders, and set clean workbook/PNG author metadata (`Thanh Tai Duong`, empty description).
- **Local Path Hygiene:** Removed 3 overlapping prototype notebooks and 1 legacy monolithic GUI script (the archived notebooks contained saved local Windows user-profile and WSL network output paths) — preserved safely in Git history on `backup/original-pre-vmpri-2026-12-17`.
