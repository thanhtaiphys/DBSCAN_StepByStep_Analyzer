"""Decoupled Tkinter desktop GUI for TOPAS-nBio DBSCAN and Step-by-Step analysis.

Fixes Pillow >= 10 compatibility (`Image.Resampling.LANCZOS` instead of removed `Image.ANTIALIAS`),
separates GUI from analytics so the package is 100% importable/testable on headless systems,
and writes charts to a clean output folder rather than cluttering raw `.phsp` directories.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

from topas_nbio_analyzer.analyzers import analyze_dbscan_directory, analyze_step_by_step_directory
from topas_nbio_analyzer.excel_export import export_summary_workbook
from topas_nbio_analyzer.plotting import plot_dbscan_summary, plot_step_by_step_breakdown


def resource_path(relative_path: str) -> Path:
    """Resolve resource path cleanly both in source mode and PyInstaller bundles."""
    base = Path(getattr(sys, "_MEIPASS", os.path.abspath(".")))
    return base / relative_path


def launch_gui() -> None:
    """Launch the interactive Tkinter TOPAS-nBio Phase-Space Analyzer."""
    from tkinter import Button, Label, Radiobutton, StringVar, Tk, filedialog, messagebox

    from PIL import Image, ImageTk

    root = Tk()
    root.title("TOPAS-nBio Phase-Space Analyzer (DBSCAN & Step-by-Step)")
    root.geometry("620x460")
    root.resizable(False, False)

    Label(
        root,
        text="TOPAS-nBio DNA Damage Phase-Space Analyzer",
        font=("Segoe UI", 14, "bold"),
        fg="#0f4c81",
    ).pack(pady=(16, 4))
    Label(
        root,
        text="DBSCAN & Step-by-Step (.phsp) Microdosimetry Toolkit — v2.0.0",
        font=("Segoe UI", 10),
        fg="#475569",
    ).pack(pady=(0, 10))

    logo_file = resource_path("banner_branding_880x300.jpg")
    if logo_file.is_file():
        try:
            img = Image.open(logo_file).resize((350, 90), Image.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(img)
            lbl_img = Label(root, image=photo)
            lbl_img.image = photo  # type: ignore[attr-defined]
            lbl_img.pack(pady=6)
        except Exception:
            pass

    method_var = StringVar(value="DBSCAN")
    status_label = Label(
        root,
        text="Select a TOPAS-nBio scoring mode and choose a folder containing .phsp files.",
        font=("Segoe UI", 11),
        wraplength=560,
    )
    status_label.pack(pady=10)

    Radiobutton(root, text="DBSCAN (6-column .phsp)", variable=method_var, value="DBSCAN", font=("Segoe UI", 11)).pack()
    Radiobutton(
        root,
        text="Step-by-Step (33-column .phsp)",
        variable=method_var,
        value="Step-by-Step",
        font=("Segoe UI", 11),
    ).pack(pady=(4, 12))

    def on_run() -> None:
        folder = filedialog.askdirectory(title="Select Directory Containing .phsp Files")
        if not folder:
            return
        out_xlsx = filedialog.asksaveasfilename(
            title="Save Excel Summary Workbook",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_xlsx:
            status_label.config(text="Save operation was canceled.")
            return

        out_path = Path(out_xlsx)
        charts_dir = out_path.parent / f"{out_path.stem}_charts"
        mode = method_var.get()

        try:
            if mode == "DBSCAN":
                df = analyze_dbscan_directory(folder)
                charts: dict[str, Path] = {}
                for rec in df.to_dict(orient="records"):
                    fname = str(rec["File Name"])
                    charts[Path(fname).stem] = plot_dbscan_summary(
                        rec, charts_dir / f"{Path(fname).stem}_dbscan.png"
                    )
                export_summary_workbook(df, out_path, chart_paths=charts)
            else:
                df = analyze_step_by_step_directory(folder)
                charts = {}
                for rec in df.to_dict(orient="records"):
                    fname = str(rec["File"])
                    fig_p = plot_step_by_step_breakdown(
                        rec, charts_dir / f"{Path(fname).stem}_pathways.png"
                    )
                    if fig_p is not None:
                        charts[Path(fname).stem] = fig_p
                export_summary_workbook(df, out_path, chart_paths=charts)

            status_label.config(text=f"Saved {len(df)} file summaries to: {out_path}")
            messagebox.showinfo("Analysis Complete", f"Processed {len(df)} .phsp files.\nSaved: {out_path}")
        except Exception as exc:
            status_label.config(text=f"Error: {exc}")
            messagebox.showerror("Analysis Error", str(exc))

    Button(
        root,
        text="Select Folder & Analyze .phsp Files",
        command=on_run,
        font=("Segoe UI", 11, "bold"),
        bg="#0f4c81",
        fg="white",
        padx=18,
        pady=8,
    ).pack(pady=12)

    root.mainloop()


if __name__ == "__main__":
    launch_gui()
