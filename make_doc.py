"""
Generates ART_Cohort_Retention_Documentation.docx in the Downloads folder.
Run: python make_doc.py
"""

import io
import os
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ─── Colour palette ───────────────────────────────────────────────────────────
DARK_BLUE  = RGBColor(0x00, 0x43, 0x7A)   # AHNi corporate dark blue
MID_BLUE   = RGBColor(0x1F, 0x6F, 0xB2)
LIGHT_BLUE = RGBColor(0xDC, 0xE6, 0xF1)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
DARK_GREY  = RGBColor(0x40, 0x40, 0x40)
GREEN      = RGBColor(0x37, 0x8F, 0x3D)
AMBER      = RGBColor(0xF9, 0xA8, 0x25)
RED        = RGBColor(0xC0, 0x39, 0x2B)


# ─── Helpers ──────────────────────────────────────────────────────────────────

def _set_cell_bg(cell, hex_colour: str):
    """Set table cell background colour."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_colour)
    tcPr.append(shd)


def _set_col_width(table, col_idx: int, width_cm: float):
    for row in table.rows:
        row.cells[col_idx].width = Cm(width_cm)


def add_heading(doc, text, level=1, colour=DARK_BLUE):
    h = doc.add_heading(text, level=level)
    h.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in h.runs:
        run.font.color.rgb = colour
        run.font.bold      = True
    return h


def add_para(doc, text, bold=False, italic=False, size=10, colour=DARK_GREY,
             space_before=0, space_after=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    run = p.add_run(text)
    run.font.name   = "Calibri"
    run.font.size   = Pt(size)
    run.font.bold   = bold
    run.font.italic = italic
    run.font.color.rgb = colour
    return p


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style="List Bullet")
    run = p.add_run(text)
    run.font.name  = "Calibri"
    run.font.size  = Pt(10)
    run.font.color.rgb = DARK_GREY
    p.paragraph_format.space_after = Pt(2)
    return p


def add_code(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent  = Cm(1)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    run = p.add_run(text)
    run.font.name = "Courier New"
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x20, 0x20, 0x80)
    return p


def simple_table(doc, headers, rows, header_hex="00437A", alt_hex="DCE6F1"):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.LEFT

    # Header row
    hdr = t.rows[0]
    for i, h in enumerate(headers):
        cell = hdr.cells[i]
        _set_cell_bg(cell, header_hex)
        run = cell.paragraphs[0].add_run(h)
        run.font.name  = "Calibri"
        run.font.bold  = True
        run.font.size  = Pt(10)
        run.font.color.rgb = WHITE
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Data rows
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = t.rows[ri + 1].cells[ci]
            if ri % 2 == 1:
                _set_cell_bg(cell, alt_hex)
            run = cell.paragraphs[0].add_run(str(val))
            run.font.name  = "Calibri"
            run.font.size  = Pt(9.5)
            run.font.color.rgb = DARK_GREY

    doc.add_paragraph()  # spacer
    return t


# ─── Pipeline diagram ─────────────────────────────────────────────────────────

def make_pipeline_diagram() -> bytes:
    """
    Draw a top-down flowchart of the 6-step pipeline.
    Returns PNG bytes.
    """
    fig, ax = plt.subplots(figsize=(9, 13))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 14)
    ax.axis("off")

    DARK = "#00437A"
    MID  = "#1F6FB2"
    LITE = "#DCE6F1"
    GRN  = "#378F3D"
    AMB  = "#F9A825"

    steps = [
        ("Step 1 — Load & Validate", "loader.py",
         "• Read all .xlsx files from baseline/ folder\n"
         "• Auto-detect RADET sheet name\n"
         "• Parse date columns\n"
         "• Run data-quality checks\n"
         "• Route failing records → Exception report\n"
         "• Load period RADETs into fast ID-lookup dicts", DARK),
        ("Step 2 — Cohort Construction", "cohort.py",
         "• Filter baseline to cohort month starters only\n"
         "• Assign cohort_label  (e.g. 'Oct 2025')\n"
         "• Calculate each patient's milestone dates\n"
         "   (ART start + 3 / 6 / 12 / 24 months)\n"
         "• Apply PEPFAR age banding and sex classification", MID),
        ("Step 3 — Viral Load Classification", "vl.py",
         "• Parse VL result as numeric\n"
         "• vl_has_result = True  if valid VL result + date\n"
         "• vl_suppressed = True  if VL < 1,000 c/mL", MID),
        ("Step 4 — Outcome Classification", "outcomes.py",
         "• For each patient × milestone:\n"
         "   – Use period RADET if available\n"
         "   – Patient absent from period RADET → IIT\n"
         "   – Fall back to baseline if no period RADET\n"
         "• Assigns one of 7 mutually exclusive outcomes\n"
         "• Adds columns: outcome_3m / 6m / 12m / 24m", MID),
        ("Step 5 — Metric Computation", "metrics.py",
         "• Aggregate outcomes by Program / State / Facility\n"
         "• Compute: crude, net & adjusted retention\n"
         "• Compute: IIT rate, mortality, transfer-out rate\n"
         "• Compute: VL coverage & suppression\n"
         "• Produce 14+ summary DataFrames", MID),
        ("Step 6 — Excel Export", "exporter.py",
         "• Write multi-sheet Power BI-ready workbook\n"
         "• Traffic-light conditional formatting\n"
         "• Frozen headers, alternating row shading\n"
         "• Cohort clearly labelled on every sheet\n"
         "• → output/All_Cohorts_retention.xlsx", GRN),
    ]

    box_h  = 1.75
    gap    = 0.30
    top_y  = 13.3
    box_x  = 0.5
    box_w  = 9.0

    for i, (title, module, detail, colour) in enumerate(steps):
        y = top_y - i * (box_h + gap)

        # Box shadow
        shadow = FancyBboxPatch(
            (box_x + 0.06, y - box_h - 0.06), box_w, box_h,
            boxstyle="round,pad=0.05",
            linewidth=0, facecolor="#CCCCCC", zorder=1,
        )
        ax.add_patch(shadow)

        # Main box
        box = FancyBboxPatch(
            (box_x, y - box_h), box_w, box_h,
            boxstyle="round,pad=0.05",
            linewidth=1.5, edgecolor=colour,
            facecolor=LITE if colour == MID else (colour + "18"),
            zorder=2,
        )
        ax.add_patch(box)

        # Left accent bar
        bar = FancyBboxPatch(
            (box_x, y - box_h), 0.25, box_h,
            boxstyle="round,pad=0.00",
            linewidth=0, facecolor=colour, zorder=3,
        )
        ax.add_patch(bar)

        # Title text
        ax.text(
            box_x + 0.45, y - 0.28, title,
            fontsize=11, fontweight="bold", color=colour,
            va="top", ha="left", zorder=4,
        )
        # Module badge
        ax.text(
            box_x + box_w - 0.15, y - 0.28, module,
            fontsize=8.5, color="white", va="top", ha="right", zorder=4,
            bbox=dict(boxstyle="round,pad=0.2", facecolor=colour, edgecolor="none"),
        )
        # Detail text
        ax.text(
            box_x + 0.45, y - 0.58, detail,
            fontsize=8.5, color="#333333",
            va="top", ha="left", zorder=4, linespacing=1.5,
        )

        # Arrow to next box
        if i < len(steps) - 1:
            ax_y = y - box_h - 0.02
            ax.annotate(
                "", xy=(5.0, ax_y - gap + 0.06),
                xytext=(5.0, ax_y),
                arrowprops=dict(
                    arrowstyle="-|>",
                    color=DARK,
                    lw=1.8,
                    mutation_scale=14,
                ),
                zorder=5,
            )

    # Title banner
    ax.text(
        5.0, 13.85,
        "ART Cohort Retention Engine — Pipeline Flow",
        fontsize=13.5, fontweight="bold",
        ha="center", va="center",
        bbox=dict(boxstyle="round,pad=0.4", facecolor=DARK, edgecolor="none"),
        color="white",
    )

    plt.tight_layout(pad=0)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=150, bbox_inches="tight",
                facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf.read()


def make_folder_diagram() -> bytes:
    """Draw the data folder structure as a simple diagram."""
    fig, ax = plt.subplots(figsize=(9, 5.5))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6)
    ax.axis("off")

    DARK = "#00437A"
    MID  = "#1F6FB2"
    LITE = "#DCE6F1"
    GRN  = "#378F3D"

    ax.text(5, 5.75, "Data Folder Structure", fontsize=12, fontweight="bold",
            ha="center",
            bbox=dict(facecolor=DARK, edgecolor="none", boxstyle="round,pad=0.4"),
            color="white")

    # data/ box
    data_box = FancyBboxPatch((0.3, 4.6), 2.2, 0.7,
        boxstyle="round,pad=0.08", facecolor=MID, edgecolor="none")
    ax.add_patch(data_box)
    ax.text(1.4, 4.95, "data/", fontsize=10.5, fontweight="bold",
            color="white", ha="center", va="center")

    cohorts = [
        ("Cohort Oct 2023/", 3.0, DARK),
        ("Cohort Nov 2023/", 5.3, DARK),
        ("Cohort Oct 2025/", 7.6, DARK),
    ]

    for label, cx, col in cohorts:
        # connector from data/ to cohort
        ax.annotate("", xy=(cx, 4.35), xytext=(1.4, 4.6),
                    arrowprops=dict(arrowstyle="-|>", color="#888888", lw=1.2,
                                   mutation_scale=10,
                                   connectionstyle="arc3,rad=0.0"))
        cbox = FancyBboxPatch((cx - 1.0, 3.75), 2.15, 0.55,
            boxstyle="round,pad=0.06", facecolor=col, edgecolor="none")
        ax.add_patch(cbox)
        ax.text(cx + 0.07, 4.02, label, fontsize=8.5, fontweight="bold",
                color="white", ha="center", va="center")

        subfolders = [
            ("baseline/", GRN, "Cohort starters"),
            ("jan2024/\n(3-month)", "#888888" if label != "Cohort Oct 2025/" else "#888888",
             "3m review" if label != "Cohort Oct 2025/" else "jan2026/\n(3-month)"),
            ("apr2024/\n(6-month)", "#888888", "6m review"),
            ("oct2024/\n(12-month)", "#888888", "12m review"),
        ]

        # Adjust subfolder labels per cohort
        if label == "Cohort Oct 2023/":
            subs = [
                ("baseline/", GRN),
                ("jan2024/", MID),
                ("apr2024/", MID),
                ("oct2024/", MID),
                ("oct2025/", MID),
            ]
        elif label == "Cohort Nov 2023/":
            subs = [
                ("baseline/", GRN),
                ("feb2024/", MID),
                ("may2024/", MID),
                ("nov2024/", MID),
                ("nov2025/", MID),
            ]
        else:
            subs = [
                ("baseline/", GRN),
                ("jan2026/", MID),
                ("apr2026/", MID),
                ("oct2026/", MID),
                ("oct2027/", MID),
            ]

        sub_y_start = 3.35
        sub_gap     = 0.58
        for si, (sname, scol) in enumerate(subs):
            sy = sub_y_start - si * sub_gap
            # connector line
            ax.plot([cx + 0.07, cx + 0.07], [3.75, sy + 0.28],
                    color="#AAAAAA", lw=0.8, zorder=0)
            sb = FancyBboxPatch((cx - 0.95, sy - 0.05), 2.05, 0.33,
                boxstyle="round,pad=0.04", facecolor=scol,
                edgecolor="white", linewidth=0.5)
            ax.add_patch(sb)
            ax.text(cx + 0.07, sy + 0.115, sname, fontsize=7.5,
                    color="white", ha="center", va="center", fontweight="bold")

    # Legend
    legend_y = 0.35
    for lx, col, label in [
        (1.0, GRN, "Baseline RADET (denominator)"),
        (5.0, MID, "Period RADET (review month)"),
    ]:
        lb = FancyBboxPatch((lx - 0.3, legend_y - 0.12), 0.55, 0.27,
            boxstyle="round,pad=0.03", facecolor=col, edgecolor="none")
        ax.add_patch(lb)
        ax.text(lx + 0.38, legend_y + 0.015, label, fontsize=8,
                color=DARK, va="center")

    plt.tight_layout(pad=0)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=150, bbox_inches="tight",
                facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf.read()


# ─── Build Word document ──────────────────────────────────────────────────────

def build_doc():
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin    = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin   = Cm(2.5)
        section.right_margin  = Cm(2.5)

    # ── Title page ───────────────────────────────────────────────────────────
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_para.paragraph_format.space_before = Pt(40)
    r = title_para.add_run("ART Cohort Retention Engine")
    r.font.name  = "Calibri"
    r.font.size  = Pt(26)
    r.font.bold  = True
    r.font.color.rgb = DARK_BLUE

    sub_para = doc.add_paragraph()
    sub_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = sub_para.add_run("Project Documentation")
    r2.font.name = "Calibri"
    r2.font.size = Pt(18)
    r2.font.color.rgb = MID_BLUE

    doc.add_paragraph()

    for line in [
        "AHNi / ACE-1 Project — BAYCentral Framework",
        "Guideline v2.0  |  May 2026",
        "Achieving Health Nigeria Initiative (AHNi)",
        "Strategic Information / MEL Unit",
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(line)
        r.font.name  = "Calibri"
        r.font.size  = Pt(12)
        r.font.color.rgb = DARK_GREY

    doc.add_paragraph()
    doc.add_paragraph()

    github_p = doc.add_paragraph()
    github_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = github_p.add_run(
        "Source: https://github.com/Achieving-Health-Nigeria-Initiative/Cohort-Analysis"
    )
    r.font.name  = "Calibri"
    r.font.size  = Pt(10)
    r.font.italic = True
    r.font.color.rgb = MID_BLUE

    doc.add_page_break()

    # ── 1. Overview ──────────────────────────────────────────────────────────
    add_heading(doc, "1. Overview", level=1)
    add_para(doc,
        "The ART Cohort Retention Engine is an automated Python pipeline that processes "
        "RADET (Routine ART Data for Evaluation Tool) Excel files and produces a "
        "formatted, Power BI-ready Excel workbook with full retention and viral load "
        "suppression metrics across all programme milestones.",
        size=10.5)
    doc.add_paragraph()
    add_para(doc, "The engine:", bold=True)
    for b in [
        "Reads RADET files from a structured folder layout — one folder per cohort month",
        "Filters each baseline RADET to only patients who started ART in that specific cohort month",
        "Classifies each patient's outcome at 3-month, 6-month, 12-month, and 24-month milestones",
        "Computes all standard PEPFAR retention and VL suppression metrics",
        "Supports multiple facilities — drop multiple .xlsx files in the same folder and they are merged automatically",
        "Runs ALL cohorts at once and writes ONE combined Excel workbook with the cohort clearly labelled on every sheet",
    ]:
        add_bullet(doc, b)

    doc.add_paragraph()

    # ── 2. How to Run ────────────────────────────────────────────────────────
    add_heading(doc, "2. How to Run", level=1)

    add_para(doc, "Run a single cohort:", bold=True)
    add_code(doc, "python main.py --data \"data/Cohort Oct 2025\"")
    add_para(doc, "Output:  output/Cohort_Oct_2025_retention.xlsx", italic=True, colour=MID_BLUE)
    doc.add_paragraph()

    add_para(doc, "Run ALL cohorts at once — produces ONE combined workbook:", bold=True)
    add_code(doc, "python main.py --data data/")
    add_para(doc, "Output:  output/All_Cohorts_retention.xlsx", italic=True, colour=MID_BLUE)
    doc.add_paragraph()

    add_para(doc, "Optional parameters:", bold=True)
    simple_table(doc,
        ["Parameter", "Example", "Purpose"],
        [
            ["--ref-date", "--ref-date 2026-03-31", "Override today's reference date"],
            ["--output",   "--output results/oct.xlsx", "Custom output path (single cohort only)"],
            ["--cohort-start", "--cohort-start 2025-10", "Force cohort month (single cohort only)"],
        ]
    )

    # ── 3. Pipeline Diagram ──────────────────────────────────────────────────
    add_heading(doc, "3. Pipeline — How It Works", level=1)
    add_para(doc,
        "The engine runs six sequential steps. Each step is a separate Python module "
        "that takes the output of the previous step as input.",
        size=10.5)
    doc.add_paragraph()

    # Insert pipeline diagram
    png = make_pipeline_diagram()
    buf = io.BytesIO(png)
    doc.add_picture(buf, width=Inches(6.3))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph()

    # Step descriptions
    steps_desc = [
        ("Step 1 — Load & Validate (loader.py)",
         [
             "Opens all .xlsx files in the baseline/ folder; merges multiple files automatically",
             "Auto-detects the RADET worksheet name: radet, CombinedRADET, radet_data, Sheet1",
             "Parses all date columns to proper date objects",
             "Runs data quality checks — failing records go to the Exception report, not silently dropped",
             "Loads each period RADET into a fast patient ID → row lookup dictionary",
         ]),
        ("Step 2 — Cohort Construction (cohort.py)",
         [
             "Filters the baseline to only patients who started ART in the cohort month",
             "Assigns cohort_label (e.g. 'Oct 2025') and cohort_month (e.g. '2025-10')",
             "Calculates each patient's individual milestone dates (ART start + 3/6/12/24 months)",
             "Applies PEPFAR age banding and sex classification",
         ]),
        ("Step 3 — Viral Load Classification (vl.py)",
         [
             "Parses the VL result column as numeric",
             "vl_has_result = True if a valid numeric VL result and VL date exist",
             "vl_suppressed = True if VL result < 1,000 c/mL (PEPFAR TX_PVLS definition)",
         ]),
        ("Step 4 — Outcome Classification (outcomes.py)",
         [
             "For each patient × milestone: uses the period RADET if available, otherwise falls back to baseline",
             "A patient absent from the period RADET is automatically classified as IIT",
             "Applies the 7-category priority order (see Section 6)",
             "Adds columns: outcome_3m, outcome_6m, outcome_12m, outcome_24m",
         ]),
        ("Step 5 — Metric Computation (metrics.py)",
         [
             "Aggregates outcomes by Program-wide, State, Facility, Cohort, Sex × Age band",
             "Computes crude, net, and adjusted retention",
             "Computes IIT rate, mortality rate, transfer-out rate, unresolved rate",
             "Computes VL coverage and suppression metrics",
             "Produces 14+ summary DataFrames",
         ]),
        ("Step 6 — Excel Export (exporter.py)",
         [
             "Writes a multi-sheet Excel workbook with traffic-light conditional formatting",
             "Frozen header rows, alternating row shading, auto-fitted column widths",
             "Cohort and Cohort month columns on every summary sheet",
             "Cover sheet with run metadata and colour key",
         ]),
    ]

    for title, bullets in steps_desc:
        add_para(doc, title, bold=True, colour=DARK_BLUE, size=10.5,
                 space_before=6, space_after=2)
        for b in bullets:
            add_bullet(doc, b)
        doc.add_paragraph()

    doc.add_page_break()

    # ── 4. Folder Structure ──────────────────────────────────────────────────
    add_heading(doc, "4. Data Folder Setup", level=1)
    add_para(doc,
        "Each cohort lives in its own named folder. Period subfolder names are derived "
        "automatically from the cohort start month — no configuration needed.",
        size=10.5)
    doc.add_paragraph()

    # Insert folder diagram
    png2 = make_folder_diagram()
    buf2  = io.BytesIO(png2)
    doc.add_picture(buf2, width=Inches(6.3))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph()

    add_para(doc, "Key rules:", bold=True)
    for b in [
        "The baseline RADET contains ALL facility patients — the engine filters to cohort month starters only",
        "If a period folder is missing, the engine uses the baseline status and prints a warning",
        "Multiple .xlsx files in the same folder are merged automatically (multi-facility support)",
        "Cohort folder name must match 'Cohort MMM YYYY' (e.g. 'Cohort Oct 2025') for auto-detection",
    ]:
        add_bullet(doc, b)
    doc.add_paragraph()

    # ── 5. Output Sheets ─────────────────────────────────────────────────────
    add_heading(doc, "5. Output Workbook — Sheets Explained", level=1)
    simple_table(doc,
        ["Sheet", "Contents"],
        [
            ["Cover", "Run metadata, parameters, colour key"],
            ["Program Summary", "One row per State × Facility × Cohort × Milestone, all metrics"],
            ["Facility 3m / 6m / 12m / 24m", "Facility breakdown per milestone — includes Cohort column, ranked by net retention"],
            ["State Summary", "All milestones side by side per State × Cohort"],
            ["State 3m / 6m / 12m / 24m", "State-level aggregation per milestone — includes Cohort column"],
            ["Disagg 3m / 6m / 12m / 24m", "Sex × PEPFAR age band breakdown — includes Cohort, State, Facility columns"],
            ["Client Detail", "Full client-level table — direct Power BI source, one row per patient"],
            ["Data Quality", "Exception report for records excluded from analysis"],
        ]
    )
    add_para(doc,
        "Every sheet that carries numeric data includes Cohort and Cohort month columns "
        "so rows are always unambiguous when multiple cohorts are combined.",
        italic=True, colour=MID_BLUE, size=9.5)
    doc.add_paragraph()

    # ── 6. Metrics ───────────────────────────────────────────────────────────
    add_heading(doc, "6. Metrics Computed", level=1)
    simple_table(doc,
        ["Metric", "Formula"],
        [
            ["Cohort size (n)", "Total patients due at milestone"],
            ["Retained/Active (n)", "Active + Returned to Treatment"],
            ["IIT (n)", "Interrupted treatment count"],
            ["Transferred Out (n)", "Documented transfers"],
            ["Stopped Treatment (n)", "Formally discontinued"],
            ["Died (n)", "Documented deaths"],
            ["Unknown/Unresolved (n)", "Outcome not determinable (data quality flag)"],
            ["Net denominator", "Cohort size − Transferred Out"],
            ["Adjusted denominator", "Net denominator − Died"],
            ["Crude retention (%)", "Retained ÷ Cohort size × 100"],
            ["Net retention (%)", "Retained ÷ Net denominator × 100"],
            ["Adjusted retention (%)", "Retained ÷ Adjusted denominator × 100"],
            ["IIT rate (%)", "IIT ÷ Cohort size × 100"],
            ["Mortality rate (%)", "Died ÷ Cohort size × 100"],
            ["Transfer-out rate (%)", "Transferred Out ÷ Cohort size × 100"],
            ["Unresolved rate (%)", "Unknown ÷ Cohort size × 100"],
            ["Retained with VL result (n)", "Retained clients with a valid VL result"],
            ["VL suppressed (n)", "Retained clients with VL < 1,000 c/mL"],
            ["VL coverage among retained (%)", "VL tested ÷ Retained × 100"],
            ["VL suppression among tested (%)", "VL suppressed ÷ VL tested × 100"],
            ["Retained & suppressed (%)", "VL suppressed ÷ Cohort size × 100"],
        ]
    )

    # ── 7. Outcome Categories ────────────────────────────────────────────────
    add_heading(doc, "7. Outcome Categories", level=1)
    add_para(doc,
        "Outcomes are mutually exclusive and assigned in the following priority order:",
        size=10.5)
    doc.add_paragraph()
    simple_table(doc,
        ["Priority", "Category", "Description"],
        [
            ["1", "Transferred Out", "Documented transfer to another facility (status date ≤ milestone)"],
            ["1", "Stopped Treatment", "Formally discontinued ART (status date ≤ milestone)"],
            ["1", "Died", "Documented and verified death (status date ≤ milestone)"],
            ["2", "Returned to Treatment (RTT)", "Previously interrupted, re-engaged before milestone"],
            ["3", "IIT", "≥ 28 days overdue at milestone; or art_status = 'IIT' in RADET"],
            ["4", "Retained/Active", "On treatment, no interruption"],
            ["5", "Unknown/Unresolved", "Outcome cannot be determined — data quality flag only"],
        ]
    )
    add_para(doc,
        "A patient absent from the period RADET is automatically classified as IIT.",
        bold=True, colour=RED, size=10)
    doc.add_paragraph()

    # ── 8. IIT Definition ────────────────────────────────────────────────────
    add_heading(doc, "8. IIT Definition", level=1)
    add_para(doc,
        "A client is classified as Interrupted Treatment (IIT) when the number of days "
        "between the milestone date and the patient's last expected appointment is "
        "28 days or more.", size=10.5)
    doc.add_paragraph()
    add_para(doc, "Formula:", bold=True)
    add_code(doc,
        "Last expected appointment  =  Last pickup date + (ARV months dispensed × 30 days)\n"
        "Days overdue at milestone  =  Milestone date − Last expected appointment\n"
        "IIT  =  Days overdue ≥ 28"
    )
    doc.add_paragraph()
    for b in [
        "This definition aligns exactly with the PEPFAR MER TX_ML indicator",
        "Any patient whose RADET shows art_status = 'IIT' is always classified as IIT — no secondary date condition is applied",
        "IIT is a provisional outcome — it should trigger active tracing",
    ]:
        add_bullet(doc, b)
    doc.add_paragraph()

    # ── 9. Colour Coding ─────────────────────────────────────────────────────
    add_heading(doc, "9. Colour Coding", level=1)
    add_para(doc,
        "Traffic-light colours are applied automatically in the Excel output:",
        size=10.5)
    doc.add_paragraph()
    simple_table(doc,
        ["Indicator", "Green ✓", "Amber ⚠", "Red ✗"],
        [
            ["Retention (%)", "≥ 85%", "70 – 84%", "< 70%"],
            ["VL suppression (%)", "≥ 85%", "70 – 84%", "< 70%"],
            ["IIT rate (%)", "≤ 5%", "6 – 15%", "> 15%"],
            ["Unresolved rate (%)", "≤ 5%", "6 – 15%", "> 15%"],
        ]
    )

    # ── 10. Data Quality Checks ──────────────────────────────────────────────
    add_heading(doc, "10. Data Quality Checks", level=1)
    add_para(doc,
        "Records that fail any check are routed to the Data Quality sheet — "
        "they are never silently dropped.",
        size=10.5)
    doc.add_paragraph()
    simple_table(doc,
        ["Check", "Exclusion Reason"],
        [
            ["Missing Patient ID, ART start, last pickup, ART status, or ARV months", "Missing critical field(s)"],
            ["art_status not in recognised value set", "Unrecognised ART status"],
            ["art_status = 'Invalid - Nonexistent'", "Removed silently (not counted as error)"],
            ["ART start date is after the reference date", "ART start date in future"],
        ]
    )

    # ── 11. Adding a New Fiscal Year ─────────────────────────────────────────
    add_heading(doc, "11. Adapting to a New Fiscal Year", level=1)
    for b in [
        "Open config/settings.py",
        "Update COHORT_START and COHORT_END to the new cohort window",
        "Create the corresponding cohort folders under data/ with baseline/ subfolders",
        "Drop the new RADET files into the correct subfolders",
        "Run: python main.py --data data/",
    ]:
        add_bullet(doc, b)
    add_para(doc,
        "No other code changes are needed. Period subfolder names are always derived "
        "automatically from the cohort start month and the milestone offset.",
        italic=True, colour=MID_BLUE, size=9.5)

    # ── Save ─────────────────────────────────────────────────────────────────
    out = Path.home() / "Downloads" / "ART_Cohort_Retention_Documentation.docx"
    doc.save(str(out))
    print(f"Saved -> {out}")


if __name__ == "__main__":
    build_doc()
