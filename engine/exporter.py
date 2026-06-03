"""
engine/exporter.py
──────────────────
Step 6 of the pipeline: write the Power BI-ready multi-sheet Excel workbook.

Sheets produced
───────────────
  Cover           — run metadata and parameter log
  Program Summary — one row per cohort × milestone
  Facility Xm     — facility breakdown per milestone (3, 6, 12, 24)
  State Xm        — state breakdown per milestone
  Disagg Xm       — sex × age band disaggregation (6m and 12m)
  Client Detail   — client-level table (direct Power BI source)
  Data Quality    — exception report

Formatting conventions
──────────────────────
  Green  — retention / suppression ≥ 85%
  Amber  — retention / suppression 70–84%
  Red    — retention / suppression < 70%
  Green  — IIT / unresolved rate ≤ 5%
  Amber  — IIT / unresolved rate 6–15%
  Red    — IIT / unresolved rate > 15%
"""

from datetime import date
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config.settings import Settings


# ─────────────────────────────────────────────────────────────────────────────
# Style constants
# ─────────────────────────────────────────────────────────────────────────────

_THIN = Side(style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=True)


def _font(bold=False, size=10, color="000000", italic=False) -> Font:
    return Font(name="Arial", bold=bold, size=size, color=color, italic=italic)


# ─────────────────────────────────────────────────────────────────────────────
# Low-level cell helpers
# ─────────────────────────────────────────────────────────────────────────────

def _header_cell(cell, value: str, clr: dict):
    cell.value = value
    cell.font  = _font(bold=True, size=10, color=clr["header_fg"])
    cell.fill  = PatternFill("solid", fgColor=clr["header_bg"])
    cell.alignment = _CENTER
    cell.border    = _BORDER


def _data_cell(cell, value, alt: bool):
    raw = value
    if isinstance(value, float) and np.isnan(value):
        value = None
    cell.value     = value
    cell.font      = _font(size=10)
    cell.fill      = PatternFill("solid", fgColor="DCE6F1" if alt else "FFFFFF")
    cell.alignment = _LEFT
    cell.border    = _BORDER
    return raw  # return original for conditional formatting


def _apply_conditional_fill(cell, col_name: str, value, clr: dict):
    """Overwrite cell fill with traffic-light colour where applicable."""
    if value is None:
        return
    try:
        v = float(value)
    except (ValueError, TypeError):
        return

    if col_name in clr.get("_pct_retention", set()):
        fg = clr["good"] if v >= 85 else (clr["warn"] if v >= 70 else clr["bad"])
        cell.fill = PatternFill("solid", fgColor=fg)
    elif col_name in clr.get("_pct_alert", set()):
        fg = clr["good"] if v <= 5 else (clr["warn"] if v <= 15 else clr["bad"])
        cell.fill = PatternFill("solid", fgColor=fg)


# ─────────────────────────────────────────────────────────────────────────────
# Write a DataFrame to a worksheet
# ─────────────────────────────────────────────────────────────────────────────

def _write_df(
    ws,
    df: pd.DataFrame,
    cfg: Settings,
    start_row: int = 2,
    freeze: bool = True,
) -> int:
    """
    Write a DataFrame into worksheet `ws` starting at `start_row`.
    Returns the last row written.
    """
    clr = {
        **cfg.COLOURS,
        "_pct_retention": cfg.PCT_RETENTION_COLS,
        "_pct_alert":     cfg.PCT_ALERT_COLS,
    }
    cols = list(df.columns)

    # Header row
    for ci, col in enumerate(cols, 1):
        _header_cell(ws.cell(row=start_row, column=ci), col, clr)

    # Data rows
    last_row = start_row
    for ri, (_, row) in enumerate(df.iterrows(), start_row + 1):
        alt = ri % 2 == 0
        for ci, col in enumerate(cols, 1):
            raw = _data_cell(ws.cell(row=ri, column=ci), row[col], alt)
            _apply_conditional_fill(ws.cell(row=ri, column=ci), col, raw, clr)
        last_row = ri

    # Column widths
    for ci, col in enumerate(cols, 1):
        width = max(len(str(col)), 10) + 2
        ws.column_dimensions[get_column_letter(ci)].width = min(width, 42)

    if freeze:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)

    return last_row


# ─────────────────────────────────────────────────────────────────────────────
# Title row helper
# ─────────────────────────────────────────────────────────────────────────────

def _title_row(ws, title: str, subtitle: str, clr: dict, n_cols: int = 8):
    span = f"A1:{get_column_letter(n_cols)}1"
    ws.merge_cells(span)
    cell = ws.cell(row=1, column=1, value=title)
    cell.font      = _font(bold=True, size=13)
    cell.fill      = PatternFill("solid", fgColor=clr["section"])
    cell.alignment = _CENTER
    ws.row_dimensions[1].height = 28

    if subtitle:
        span2 = f"A2:{get_column_letter(n_cols)}2"
        ws.merge_cells(span2)
        sub = ws.cell(row=2, column=1, value=subtitle)
        sub.font      = _font(italic=True, size=10)
        sub.alignment = _CENTER


# ─────────────────────────────────────────────────────────────────────────────
# Individual sheet writers
# ─────────────────────────────────────────────────────────────────────────────

def _write_cover(wb: Workbook, radet_path: str, cfg: Settings):
    ws = wb.create_sheet("Cover")
    ws.sheet_view.showGridLines = False
    clr = cfg.COLOURS
    run_date = cfg.ref_date.strftime("%d %b %Y")

    ws.merge_cells("A1:C1")
    t = ws.cell(row=1, column=1, value="ART Cohort Retention Report")
    t.font      = _font(bold=True, size=16, color=clr["header_fg"])
    t.fill      = PatternFill("solid", fgColor=clr["header_bg"])
    t.alignment = _CENTER
    ws.row_dimensions[1].height = 36

    meta = [
        ("Report",               "ART Cohort Retention Analysis"),
        ("Framework",            "AHNi BAYCentral — ACE-1 Project"),
        ("Guideline version",    "2.0 (May 2026)"),
        ("Source RADET",         Path(radet_path).name),
        ("Reference date",       run_date),
        ("Cohort window",        f"{cfg.COHORT_START.strftime('%b %Y')} – {cfg.COHORT_END.strftime('%b %Y')}"),
        ("IIT threshold",        f"{cfg.IIT_THRESHOLD_DAYS} days"),
        ("VL suppression cut-off", f"< {cfg.VL_SUPPRESSED_THRESHOLD} c/mL"),
        ("Milestones",           ", ".join(f"{m}-month" for m in cfg.MILESTONES)),
        ("Colour key",           "Green ≥ 85%  |  Amber 70–84%  |  Red < 70%  (retention / suppression)"),
        ("",                     "Green ≤ 5%  |  Amber 6–15%  |  Red > 15%  (IIT / unresolved rate)"),
    ]
    for ri, (k, v) in enumerate(meta, 3):
        ws.cell(row=ri, column=1, value=k).font = _font(bold=True, size=11)
        ws.cell(row=ri, column=2, value=v).font = _font(size=11)

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 55


def _write_program_summary(wb: Workbook, df: pd.DataFrame, cfg: Settings):
    ws = wb.create_sheet("Program Summary")
    _title_row(ws, "Program-wide Cohort Retention Summary",
               f"All milestones | Reference date: {cfg.ref_date.strftime('%d %b %Y')}",
               cfg.COLOURS, n_cols=min(len(df.columns), 20))
    _write_df(ws, df, cfg, start_row=3)


def _write_facility_sheets(wb: Workbook, tables: dict, cfg: Settings):
    run_date = cfg.ref_date.strftime("%d %b %Y")
    for m in cfg.MILESTONES:
        key = f"Facility_{m}m"
        ws  = wb.create_sheet(f"Facility {m}m")
        t   = tables.get(key, pd.DataFrame())
        _title_row(ws, f"Facility Retention — {m}-month Milestone",
                   f"Ranked by Net retention (%) | Reference date: {run_date}",
                   cfg.COLOURS, n_cols=max(len(t.columns), 8) if not t.empty else 8)
        _write_df(ws, t, cfg, start_row=3)


def _write_state_summary(wb: Workbook, tables: dict, cfg: Settings):
    """Combined state summary — all milestones side by side, one row per State × Cohort."""
    run_date = cfg.ref_date.strftime("%d %b %Y")
    ws = wb.create_sheet("State Summary")
    t  = tables.get("State Summary", pd.DataFrame())
    _title_row(ws, "State Retention Summary — All Milestones",
               f"Yobe | Borno | Taraba | Adamawa  |  Reference date: {run_date}",
               cfg.COLOURS, n_cols=max(len(t.columns), 8) if not t.empty else 8)
    _write_df(ws, t, cfg, start_row=3)


def _write_state_sheets(wb: Workbook, tables: dict, cfg: Settings):
    run_date = cfg.ref_date.strftime("%d %b %Y")
    for m in cfg.MILESTONES:
        key = f"State_{m}m"
        ws  = wb.create_sheet(f"State {m}m")
        t   = tables.get(key, pd.DataFrame())
        _title_row(ws, f"State Retention — {m}-month Milestone",
                   f"Reference date: {run_date}",
                   cfg.COLOURS, n_cols=max(len(t.columns), 8) if not t.empty else 8)
        _write_df(ws, t, cfg, start_row=3)


def _write_disagg_sheets(wb: Workbook, tables: dict, cfg: Settings):
    run_date = cfg.ref_date.strftime("%d %b %Y")
    for m in [3, 6, 12, 24]:
        key = f"Sex_AgeBand_{m}m"
        ws  = wb.create_sheet(f"Disagg {m}m")
        t   = tables.get(key, pd.DataFrame())
        _title_row(ws, f"State / Facility / Sex / Age Band — {m}-month Milestone",
                   f"Reference date: {run_date}",
                   cfg.COLOURS, n_cols=max(len(t.columns), 8) if not t.empty else 8)
        _write_df(ws, t, cfg, start_row=3)


def _write_client_detail(wb: Workbook, df: pd.DataFrame, cfg: Settings):
    ws = wb.create_sheet("Client Detail")
    _title_row(ws, "Client-level Outcome Detail",
               "All cohort clients with milestone outcomes — connect directly to Power BI",
               cfg.COLOURS, n_cols=max(len(df.columns), 8))
    _write_df(ws, df, cfg, start_row=3, freeze=True)


def _write_data_quality(wb: Workbook, exceptions: pd.DataFrame, cfg: Settings):
    ws = wb.create_sheet("Data Quality")
    _title_row(ws, "Data Quality — Exception Report",
               f"Records excluded from analysis | Run date: {cfg.ref_date.strftime('%d %b %Y')}",
               cfg.COLOURS)
    if not exceptions.empty:
        _write_df(ws, exceptions, cfg, start_row=3)
    else:
        ws.cell(row=3, column=1,
                value="✓ No exceptions — all records passed validation.").font = _font(size=11)


# ─────────────────────────────────────────────────────────────────────────────
# Main entry point
# ─────────────────────────────────────────────────────────────────────────────

def build_excel(
    tables: dict[str, pd.DataFrame],
    exceptions: pd.DataFrame,
    radet_path: str,
    output_path: str,
    cfg: Settings,
):
    """
    Write the complete Power BI-ready Excel workbook.

    Parameters
    ----------
    tables      : dict of summary DataFrames from build_all_summaries()
    exceptions  : DataFrame of excluded records from load_radet()
    radet_path  : original RADET file path (used for metadata only)
    output_path : destination .xlsx file path
    cfg         : Settings instance
    """
    wb = Workbook()
    wb.remove(wb.active)  # remove default blank sheet

    _write_cover(wb, radet_path, cfg)
    _write_program_summary(wb, tables.get("Program Summary", pd.DataFrame()), cfg)
    _write_facility_sheets(wb, tables, cfg)
    _write_state_summary(wb, tables, cfg)
    _write_state_sheets(wb, tables, cfg)
    _write_disagg_sheets(wb, tables, cfg)
    _write_client_detail(wb, tables.get("Client Detail", pd.DataFrame()), cfg)
    _write_data_quality(wb, exceptions, cfg)

    wb.save(output_path)
    print(f"      ✓ Workbook saved → {output_path}")
