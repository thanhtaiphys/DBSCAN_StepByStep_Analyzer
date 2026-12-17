"""Excel workbook export with safe unique sheet naming, embedded charts, and clean metadata."""

from __future__ import annotations

import re
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.utils.dataframe import dataframe_to_rows

_INVALID_SHEET_CHARS = re.compile(r"[:\\/?*\[\]]")


def sanitize_sheet_name(raw_name: str, existing: set[str]) -> str:
    """Create a valid, collision-free Excel worksheet title (<= 31 characters)."""
    cleaned = _INVALID_SHEET_CHARS.sub("_", raw_name).strip() or "Sheet"
    base = cleaned[:31]
    candidate = base
    idx = 1
    while candidate in existing:
        suffix = f"_{idx}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        idx += 1
    existing.add(candidate)
    return candidate


def _apply_clean_metadata(wb: Workbook) -> None:
    """Set explicit author metadata (never leaving default 'openpyxl' library tags)."""
    now = datetime.now(timezone.utc).replace(tzinfo=None)
    wb.properties.creator = "Thanh Tai Duong"
    wb.properties.lastModifiedBy = "Thanh Tai Duong"
    wb.properties.description = ""
    wb.properties.created = now
    wb.properties.modified = now


def export_summary_workbook(
    summary_df: pd.DataFrame,
    output_xlsx: str | Path,
    *,
    chart_paths: dict[str, Path] | None = None,
    summary_sheet_title: str = "Summary",
) -> Path:
    """Export summary DataFrame and optional per-file PNG charts into a clean Excel workbook."""
    out = Path(output_xlsx)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    _apply_clean_metadata(wb)

    ws = wb.active
    ws.title = summary_sheet_title
    used_names = {summary_sheet_title}

    if not summary_df.empty:
        for row in dataframe_to_rows(summary_df, index=False, header=True):
            ws.append(row)
    else:
        ws.append(list(summary_df.columns))

    for label, img_path in (chart_paths or {}).items():
        if img_path.is_file():
            title = sanitize_sheet_name(label, used_names)
            sheet = wb.create_sheet(title=title)
            sheet.add_image(ExcelImage(str(img_path)), "A1")

    wb.save(str(out))
    return out
