"""Tests for Excel metadata compliance, sheet-name sanitization, PNG metadata, and CLI demo."""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook
from PIL import Image

from topas_nbio_analyzer.cli import main as cli_main
from topas_nbio_analyzer.cli import run_synthetic_demo
from topas_nbio_analyzer.excel_export import sanitize_sheet_name


def test_sanitize_sheet_name_handles_collisions_and_illegal_chars() -> None:
    used: set[str] = {"Summary"}
    a = sanitize_sheet_name("very_long_radionuclide_simulation_run_alpha_001:bad*chars?", used)
    b = sanitize_sheet_name("very_long_radionuclide_simulation_run_alpha_002:bad*chars?", used)
    assert len(a) <= 31 and len(b) <= 31
    assert a != b
    for ch in ":\\/?*[]":
        assert ch not in a and ch not in b


def test_demo_excel_and_png_metadata_compliance(tmp_path: Path) -> None:
    info = run_synthetic_demo(tmp_path)
    assert info["dbscan_files"] == "2"
    assert info["step_by_step_files"] == "2"

    for xlsx_key in ("dbscan_xlsx", "step_by_step_xlsx"):
        wb = load_workbook(info[xlsx_key])
        assert wb.properties.creator == "Thanh Tai Duong"
        assert wb.properties.lastModifiedBy == "Thanh Tai Duong"
        assert (wb.properties.description or "") == ""
        assert "Summary" in wb.sheetnames
        assert len(wb.sheetnames) == 3  # Summary + 2 embedded chart sheets

    for img_key in ("sample_dbscan_chart", "sample_sbs_chart"):
        with Image.open(info[img_key]) as im:
            assert im.info.get("Author") == "Thanh Tai Duong"


def test_cli_demo_exit_zero(tmp_path: Path) -> None:
    assert cli_main(["demo", "--output-dir", str(tmp_path / "cli_out")]) == 0
