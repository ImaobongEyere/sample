/**
 * ART Cohort Retention Engine — Word Documentation Generator (v2.0)
 * Produces: ART_Cohort_Retention_Engine_Documentation.docx
 */

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, PageBreak, LevelFormat,
  ExternalHyperlink, TabStopType, TabStopPosition,
} = require("docx");
const fs = require("fs");
const path = require("path");

// ─── Colour palette ──────────────────────────────────────────────────────────
const C = {
  darkBlue: "1F497D",
  midBlue: "2E75B6",
  lightBlue: "BDD7EE",
  paleBlue: "DDEEFF",
  green: "375623",
  greenBg: "C6EFCE",
  amber: "9C5700",
  amberBg: "FFEB9C",
  red: "9C0006",
  redBg: "FFC7CE",
  white: "FFFFFF",
  black: "000000",
  gray: "595959",
  lightGray: "F2F2F2",
  headerBg: "1F497D",
};

// ─── Border helper ───────────────────────────────────────────────────────────
const border = (color = "CCCCCC", size = 4) => ({
  style: BorderStyle.SINGLE, size, color,
});
const allBorders = (color = "CCCCCC", size = 4) => ({
  top: border(color, size), bottom: border(color, size),
  left: border(color, size), right: border(color, size),
});
const noBorder = () => ({
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
});

// ─── Spacing presets ─────────────────────────────────────────────────────────
const sp = (before = 0, after = 0) => ({ before, after });

// ─── Paragraph helpers ───────────────────────────────────────────────────────
function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    children: [new TextRun({ text, font: "Arial", size: 36, bold: true, color: C.darkBlue })],
    spacing: sp(360, 120),
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: C.midBlue, space: 4 } },
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    children: [new TextRun({ text, font: "Arial", size: 28, bold: true, color: C.midBlue })],
    spacing: sp(240, 80),
  });
}

function h3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    children: [new TextRun({ text, font: "Arial", size: 24, bold: true, color: C.gray })],
    spacing: sp(180, 60),
  });
}

function para(text, opts = {}) {
  return new Paragraph({
    spacing: sp(40, 80),
    children: [new TextRun({ text, font: "Arial", size: 22, color: C.black, ...opts })],
  });
}

function paraRuns(runs) {
  return new Paragraph({
    spacing: sp(40, 80),
    children: runs.map(r => new TextRun({ font: "Arial", size: 22, color: C.black, ...r })),
  });
}

function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    children: [new TextRun({ text, font: "Arial", size: 22, color: C.black })],
    spacing: sp(30, 30),
  });
}

function numbered(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "numbers", level },
    children: [new TextRun({ text, font: "Arial", size: 22, color: C.black })],
    spacing: sp(30, 30),
  });
}

function code(text) {
  return new Paragraph({
    spacing: sp(30, 30),
    shading: { fill: "F2F2F2", type: ShadingType.CLEAR },
    children: [new TextRun({ text, font: "Courier New", size: 18, color: "2B2B2B" })],
    indent: { left: 360, right: 360 },
    border: {
      left: { style: BorderStyle.SINGLE, size: 12, color: C.midBlue, space: 4 },
    },
  });
}

function blank() {
  return new Paragraph({ children: [new TextRun("")], spacing: sp(0, 0) });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

function divider() {
  return new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.lightBlue, space: 2 } },
    spacing: sp(120, 120),
    children: [new TextRun("")],
  });
}

// ─── Table helpers ───────────────────────────────────────────────────────────
function headerCell(text, width, bgColor = C.headerBg) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    borders: allBorders(C.midBlue, 6),
    shading: { fill: bgColor, type: ShadingType.CLEAR },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      alignment: AlignmentType.LEFT,
      children: [new TextRun({ text, font: "Arial", size: 20, bold: true, color: C.white })],
    })],
  });
}

function dataCell(text, width, bgColor = C.white, bold = false) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    borders: allBorders("CCCCCC", 4),
    shading: { fill: bgColor, type: ShadingType.CLEAR },
    margins: { top: 60, bottom: 60, left: 120, right: 120 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      children: [new TextRun({ text, font: "Arial", size: 20, bold, color: C.black })],
    })],
  });
}

function makeTable(headers, rows, widths) {
  const totalWidth = widths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: totalWidth, type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({
        tableHeader: true,
        children: headers.map((h, i) => headerCell(h, widths[i])),
      }),
      ...rows.map((row, ri) => new TableRow({
        children: row.map((cell, ci) => {
          const bg = ri % 2 === 1 ? "EBF2FA" : C.white;
          if (typeof cell === "object") {
            return new TableCell({
              width: { size: widths[ci], type: WidthType.DXA },
              borders: allBorders("CCCCCC", 4),
              shading: { fill: cell.bg || bg, type: ShadingType.CLEAR },
              margins: { top: 60, bottom: 60, left: 120, right: 120 },
              verticalAlign: VerticalAlign.CENTER,
              children: [new Paragraph({
                children: [new TextRun({
                  text: cell.text, font: "Arial", size: 20,
                  bold: cell.bold || false, color: cell.color || C.black,
                })],
              })],
            });
          }
          return dataCell(cell, widths[ci], bg);
        }),
      })),
    ],
  });
}

// ─── Cover page ──────────────────────────────────────────────────────────────
function coverPage() {
  return [
    blank(), blank(), blank(), blank(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: sp(0, 60),
      children: [new TextRun({ text: "ART COHORT RETENTION ENGINE", font: "Arial", size: 56, bold: true, color: C.darkBlue })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: sp(0, 120),
      children: [new TextRun({ text: "Technical Documentation  |  Version 2.0", font: "Arial", size: 28, color: C.midBlue })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      border: { bottom: { style: BorderStyle.SINGLE, size: 16, color: C.midBlue, space: 4 } },
      spacing: sp(0, 200),
      children: [new TextRun("")],
    }),
    blank(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: sp(60, 30),
      children: [new TextRun({ text: "AHNi / ACE-1 Project", font: "Arial", size: 26, bold: true, color: C.gray })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: sp(0, 30),
      children: [new TextRun({ text: "BAYCentral Framework  |  Guideline v2.0", font: "Arial", size: 24, color: C.gray })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: sp(0, 30),
      children: [new TextRun({ text: "Achieving Health Nigeria Initiative (AHNi)", font: "Arial", size: 24, color: C.gray })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: sp(0, 30),
      children: [new TextRun({ text: "Strategic Information / MEL Unit", font: "Arial", size: 24, color: C.gray })],
    }),
    blank(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: sp(60, 0),
      children: [new TextRun({ text: "May 2026", font: "Arial", size: 24, color: C.gray })],
    }),
    pageBreak(),
  ];
}

// ─── Section 1: Overview ─────────────────────────────────────────────────────
function section1() {
  return [
    h1("1. Project Overview"),
    para("The ART Cohort Retention Engine is an automated pipeline for PEPFAR/AHNi HIV programme analysis. It takes monthly RADET (Routine ART Data Export Tool) line-list snapshots from multiple facilities, runs cohort construction, viral load classification and outcome classification across four milestone points (3, 6, 12 and 24 months), and produces a Power BI-ready multi-sheet Excel workbook."),
    blank(),
    makeTable(
      ["Attribute", "Value"],
      [
        ["Programme", "ACE-1 / AHNi Nigeria"],
        ["Framework", "BAYCentral v2.0"],
        ["Guideline", "PEPFAR MER Indicator Reference Guide"],
        ["IIT threshold", "28 days overdue (PEPFAR MER definition)"],
        ["VL suppression", "< 1,000 c/mL (TX_PVLS definition)"],
        ["Fiscal year", "October 2023 – September 2026"],
        ["Milestones", "3m, 6m, 12m, 24m from ART start"],
        ["Output format", "Multi-sheet Excel (.xlsx)  +  Power BI-ready"],
      ],
      [3200, 6160]
    ),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 2: System Requirements ─────────────────────────────────────────
function section2() {
  return [
    h1("2. System Requirements"),
    h2("2.1  Software"),
    makeTable(
      ["Package", "Version", "Purpose"],
      [
        ["Python", "≥ 3.11", "Runtime"],
        ["pandas", "≥ 2.0", "Data processing"],
        ["openpyxl", "≥ 3.1", "Excel read/write"],
        ["numpy", "latest", "Numeric support"],
        ["azure-storage-blob", "≥ 12.19", "Azure download"],
        ["python-dotenv", "≥ 1.0", "Credentials from .env"],
      ],
      [2400, 1800, 5160]
    ),
    blank(),
    h2("2.2  Installation"),
    code("pip install -r requirements.txt"),
    blank(),
    h2("2.3  Azure credentials (optional)"),
    para("Create a file named .env in the project root with the following content (replace values with your actual credentials):"),
    code("AZURE_STORAGE_CONN_STR=DefaultEndpointsProtocol=https;AccountName=...;AccountKey=...;EndpointSuffix=core.windows.net"),
    code("AZURE_CONTAINER_NAME=combine-radets-xls"),
    para("If the .env file is absent or credentials are not set, the engine runs in local-only mode — Azure download is silently skipped.", { color: C.gray }),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 3: Folder Structure ─────────────────────────────────────────────
function section3() {
  return [
    h1("3. Data Folder Structure & Folder Resolution"),

    // 3.1 Flat layout
    h2("3.1  Flat monthly layout (v2.0)"),
    para("Version 2.0 replaced 160 nested subfolders with a simple flat layout: one folder per calendar month. Each folder holds the combined RADET Excel file(s) for that month. The engine derives which folders to use for each cohort and milestone automatically — no manual configuration required."),
    blank(),
    code("data/"),
    code("  oct2023/    <- October 2023 RADET snapshot"),
    code("  nov2023/    <- November 2023 RADET snapshot"),
    code("  dec2023/"),
    code("  jan2024/    <- January 2024 RADET snapshot"),
    code("  apr2024/"),
    code("  jul2024/"),
    code("  oct2024/"),
    code("  jan2025/"),
    code("  apr2025/"),
    code("  jul2025/"),
    code("  oct2025/"),
    code("  jan2026/"),
    code("  apr2026/"),
    code("  oct2026/    <- future months: downloaded from Azure when needed"),
    code("  oct2027/"),
    blank(),

    // 3.2 Two core functions
    h2("3.2  The two core functions that drive resolution"),
    para("All folder resolution flows through two small pure functions in engine/utils.py."),
    blank(),

    h3("add_months(date, N)  —  calendar-safe month arithmetic"),
    para("Adds N whole calendar months to a date. It clamps the result to the last valid day of the target month, so there are never invalid dates like February 31."),
    blank(),
    makeTable(
      ["Input date", "Months added", "Result"],
      [
        ["2025-10-01", "+3", "2026-01-01"],
        ["2025-10-01", "+6", "2026-04-01"],
        ["2025-10-01", "+12", "2026-10-01"],
        ["2025-10-01", "+24", "2027-10-01"],
        ["2024-01-31", "+1", "2024-02-29  (clamped — Feb has no 31st)"],
        ["2023-08-31", "+6", "2024-02-29  (clamped — leap year)"],
      ],
      [2200, 1600, 5560]
    ),
    blank(),

    h3("period_folder_name(cohort_start, milestone_months)  —  date to folder name"),
    para("Calls add_months() on the cohort start date, then formats the result as a 3-letter month abbreviation followed by a 4-digit year, all lowercase. This is the exact folder name the engine will look for on disk."),
    blank(),
    makeTable(
      ["cohort_start", "milestone_months", "add_months result", "Folder name"],
      [
        ["2025-10-01", "0  (baseline)", "2025-10-01", "oct2025/"],
        ["2025-10-01", "3", "2026-01-01", "jan2026/"],
        ["2025-10-01", "6", "2026-04-01", "apr2026/"],
        ["2025-10-01", "12", "2026-10-01", "oct2026/"],
        ["2025-10-01", "24", "2027-10-01", "oct2027/"],
        ["2023-10-01", "3", "2024-01-01", "jan2024/"],
        ["2023-10-01", "6", "2024-04-01", "apr2024/"],
        ["2023-10-01", "12", "2024-10-01", "oct2024/"],
        ["2023-10-01", "24", "2025-10-01", "oct2025/"],
      ],
      [2000, 1800, 2200, 3360]
    ),
    blank(),

    // 3.3 What load_all_periods does
    h2("3.3  What the engine does with those folder names"),
    para("For every cohort the engine runs load_all_periods() which resolves and loads each folder in sequence:"),
    blank(),

    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [1100, 2400, 5860],
      rows: [
        new TableRow({
          tableHeader: true,
          children: [headerCell("Step", 1100), headerCell("Folder", 2400), headerCell("What happens", 5860)],
        }),
        ...[
          ["Baseline\n(milestone 0)", "oct2025/",
            "Load ALL .xlsx files in the folder. Run data quality checks. Then FILTER rows to keep only patients whose ART start date falls within the cohort month (e.g. 1 Oct 2025 – 31 Oct 2025). A typical combined RADET has ~200,000 total rows; only ~500–600 of those are October starters. The filtered set becomes the cohort denominator."],
          ["3m milestone", "jan2026/",
            "Load ALL .xlsx files. No filter — every patient in the RADET is loaded. Build a lookup dictionary keyed by Patient ID: {patient_id: row_dict}. This lookup is used in Step 4 (outcome classification) to find each cohort member's status at the 3-month point."],
          ["6m milestone", "apr2026/",
            "Same as 3m — load all rows, build lookup dict. If a cohort member is absent from this RADET, the engine automatically classifies them as IIT at the 6-month milestone."],
          ["12m milestone", "oct2026/",
            "Same process. If the folder is empty, the engine attempts an Azure download first. If the blob is not yet available (the month is in the future), the folder stays empty and the engine prints a warning: [!] oct2026/ empty -- 12m milestone will use baseline status. Outcome classification then falls back to the patient's baseline RADET row."],
          ["24m milestone", "oct2027/",
            "Same process and same fallback. For recent cohorts (e.g. Oct 2025), the 24-month RADET does not exist yet. The engine handles this gracefully — 24m outcomes are marked 'Not yet due' for any patient whose milestone date is still in the future."],
        ].map(([step, folder, desc], i) => new TableRow({
          children: [
            new TableCell({
              width: { size: 1100, type: WidthType.DXA },
              borders: allBorders(C.midBlue, 4),
              shading: { fill: i % 2 === 0 ? "EBF2FA" : C.white, type: ShadingType.CLEAR },
              margins: { top: 80, bottom: 80, left: 100, right: 100 },
              verticalAlign: VerticalAlign.CENTER,
              children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: step, font: "Arial", size: 18, bold: true, color: C.darkBlue })] })],
            }),
            new TableCell({
              width: { size: 2400, type: WidthType.DXA },
              borders: allBorders("CCCCCC", 4),
              shading: { fill: i % 2 === 0 ? "EBF2FA" : C.white, type: ShadingType.CLEAR },
              margins: { top: 80, bottom: 80, left: 100, right: 100 },
              verticalAlign: VerticalAlign.CENTER,
              children: [new Paragraph({ children: [new TextRun({ text: folder, font: "Courier New", size: 19, bold: true, color: C.midBlue })] })],
            }),
            new TableCell({
              width: { size: 5860, type: WidthType.DXA },
              borders: allBorders("CCCCCC", 4),
              shading: { fill: i % 2 === 0 ? "EBF2FA" : C.white, type: ShadingType.CLEAR },
              margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: desc, font: "Arial", size: 19, color: C.black })] })],
            }),
          ],
        })),
      ],
    }),
    blank(),

    // 3.4 One folder, many cohorts
    h2("3.4  One folder serves multiple cohorts simultaneously"),
    para("This is the key efficiency of the flat layout. The same physical folder — and the same downloaded file — is referenced by several cohorts at once, each treating it as a different milestone. The file is never duplicated on disk."),
    blank(),
    para("Example: what jan2026/ means to each cohort that references it:"),
    blank(),
    makeTable(
      ["Cohort start", "Milestone", "Why jan2026/ is used"],
      [
        ["October 2025", "3-month review", "Oct 2025 + 3 months = Jan 2026"],
        ["July 2025", "6-month review", "Jul 2025 + 6 months = Jan 2026"],
        ["January 2025", "12-month review", "Jan 2025 + 12 months = Jan 2026"],
        ["January 2024", "24-month review", "Jan 2024 + 24 months = Jan 2026"],
      ],
      [2200, 2000, 5160]
    ),
    blank(),
    para("Another example — oct2025/ is simultaneously:"),
    blank(),
    makeTable(
      ["Cohort start", "Role of oct2025/"],
      [
        ["October 2025", "Baseline — filtered to Oct 2025 ART starters only"],
        ["July 2025", "3-month milestone — all patients loaded, no filter"],
        ["April 2025", "6-month milestone"],
        ["October 2024", "12-month milestone"],
        ["October 2023", "24-month milestone"],
      ],
      [2600, 6760]
    ),
    blank(),
    paraRuns([
      { text: "Important: ", bold: true, color: C.midBlue },
      { text: "When the folder is loaded as the baseline, the engine filters rows to the cohort month only. When it is loaded as a period milestone, all rows are loaded and a full patient-ID lookup is built. The same file, two different uses." },
    ]),
    blank(),

    // 3.5 Fallback when folder is empty
    h2("3.5  What happens when a folder is empty or missing"),
    para("The engine never crashes when a period folder is absent. It follows a three-step fallback:"),
    blank(),
    numbered("Check if local folder contains any .xlsx file (not a temp ~$ file)."),
    numbered("If empty — attempt Azure download for the end-of-month snapshot."),
    numbered("If Azure returns no blob (month not yet available) — print a warning and skip the milestone. Outcome classification for that milestone falls back to the patient's baseline RADET row."),
    blank(),
    para("Console output when a period folder is unavailable:"),
    code("  [!] oct2026/ empty -- 12m milestone will use baseline status"),
    code("  [!] oct2027/ empty -- 24m milestone will use baseline status"),
    blank(),
    paraRuns([
      { text: "Not yet due: ", bold: true },
      { text: "Any client whose milestone date is later than today's reference date is assigned the outcome " },
      { text: "Not yet due", bold: true },
      { text: " and is excluded from all denominators. This prevents artefacts from immature cohorts where most clients have not reached the review point yet." },
    ]),
    blank(),

    // 3.6 Multiple facilities
    h2("3.6  Multiple facilities in one folder"),
    para("Drop multiple .xlsx files in the same monthly folder and the engine merges them automatically. Each file is read separately, sheet auto-detected, and all rows concatenated. For baseline loading the merged set is then filtered to the cohort month. For period loading a deduplication step keeps the most recent pickup date per Patient ID across all files."),
    blank(),
    code("oct2025/"),
    code("  FacilityA_RADET_Oct2025.xlsx    <- 45,000 rows"),
    code("  FacilityB_RADET_Oct2025.xlsx    <- 38,000 rows"),
    code("  FacilityC_RADET_Oct2025.xlsx    <- 22,000 rows"),
    code("  ---- merged result: 105,000 rows, then filtered to cohort month ----"),
    blank(),
    para("The Facility Name column is preserved on every row so subsequent grouping in metrics.py correctly separates each facility's retention figures.", { color: C.gray }),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 4: Azure Blob Integration ───────────────────────────────────────
function section4() {
  return [
    h1("4. Azure Blob Storage Integration"),
    h2("4.1  Overview"),
    para("The engine integrates transparently with Azure Blob Storage. Whenever a monthly folder is empty, the engine connects to Azure and downloads the end-of-month combined RADET automatically. If the file already exists locally, Azure is never contacted (cache-first)."),
    blank(),
    makeTable(
      ["Behaviour", "Detail"],
      [
        ["Cache-first", "If the local folder contains any .xlsx file, download is skipped entirely"],
        ["Auto-detect month", "Engine calculates the last day of the target month automatically"],
        ["Blob naming", "{YYYY-MM-DD}/ACE-1_Combined_RADET-{YYYY-MM-DD}.xlsx"],
        ["Container default", "combine-radets-xls"],
        ["Graceful fallback", "If Azure is not configured or blob not found, local-only mode continues"],
        ["Triggered by", "Both single-cohort mode and batch mode (all cohorts)"],
      ],
      [3000, 6360]
    ),
    blank(),
    h2("4.2  Blob naming convention"),
    para("Azure blobs are stored in virtual date-named folders. The engine always targets the end-of-month snapshot:"),
    code("Container: combine-radets-xls"),
    code("Blob path:  {YYYY-MM-DD}/ACE-1_Combined_RADET-{YYYY-MM-DD}.xlsx"),
    code(""),
    code("Example for October 2025:"),
    code("  2025-10-31/ACE-1_Combined_RADET-2025-10-31.xlsx"),
    blank(),
    h2("4.3  Download flow"),
    numbered("Check local folder for any .xlsx file  →  if found, return immediately (cache hit)"),
    numbered("Read AZURE_STORAGE_CONN_STR and AZURE_CONTAINER_NAME from environment"),
    numbered("If credentials absent or invalid  →  skip silently (local-only mode)"),
    numbered("Connect to Azure BlobServiceClient, list blobs with end-of-month prefix"),
    numbered("If no match found  →  return False (folder stays empty, milestone uses baseline fallback)"),
    numbered("Download first matching blob to local folder and print progress"),
    numbered("Return True  —  subsequent runs use the cached file"),
    blank(),
    h2("4.4  Console output during download"),
    code("  [Azure] Downloading  2025-10-31/ACE-1_Combined_RADET-2025-10-31.xlsx"),
    code("          -> data\\oct2025/"),
    code("  [Azure] Done (85.3 MB)"),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 5: Pipeline ─────────────────────────────────────────────────────
function section5() {
  return [
    h1("5. Six-Step Pipeline"),
    para("Every cohort passes through six sequential steps. Steps 1–4 run per cohort; steps 5–6 run once on the combined data (batch mode) or on the single cohort (single-cohort mode)."),
    blank(),

    // Pipeline flow diagram as table
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [1400, 7960],
      rows: [
        ...[
          ["Step 1", "Load & Validate RADETs", "engine/loader.py",
            "Reads all .xlsx files from the baseline and period monthly folders. Validates critical fields (Patient ID, ART start, last pickup, ARV months, ART status). Routes invalid records to Data Quality exception sheet. Returns a clean DataFrame plus a period_lookups dictionary keyed by milestone."],
          ["Step 2", "Cohort Construction", "engine/cohort.py",
            "Filters baseline records to clients who started ART within the configured cohort window (COHORT_START – COHORT_END). Assigns cohort_label (e.g. “Oct 2025”), cohort_month, and milestone dates for each client."],
          ["Step 3", "Viral Load Classification", "engine/vl.py",
            "Classifies each client’s viral load status: has_result (numeric VL with a date), suppressed (< 1,000 c/mL), and eligibility flags. Uses baseline VL columns at this stage; period-specific VL is handled in Step 4."],
          ["Step 4", "Outcome Classification", "engine/outcomes.py",
            "Assigns one of seven mutually exclusive outcomes at each milestone (3m, 6m, 12m, 24m). Uses period-RADET data when available; falls back to baseline for missing periods. See Section 6 for priority order."],
          ["Step 5", "Metrics Computation", "engine/metrics.py",
            "Aggregates outcomes into retention metrics (crude, net, adjusted), IIT rate, mortality rate, transfer-out rate, VL coverage, VL suppression, and composite indicators. Groups by State × Facility × Cohort × Milestone."],
          ["Step 6", "Excel Export", "engine/exporter.py",
            "Writes the multi-sheet workbook with conditional formatting (green/amber/red), frozen headers, auto-column widths, and colour-coded outcome columns. Every summary sheet carries Cohort and Cohort month columns."],
        ].map(([step, name, module, desc], i) => new TableRow({
          children: [
            new TableCell({
              width: { size: 1400, type: WidthType.DXA },
              borders: allBorders(C.midBlue, 6),
              shading: { fill: C.headerBg, type: ShadingType.CLEAR },
              margins: { top: 100, bottom: 100, left: 100, right: 100 },
              verticalAlign: VerticalAlign.CENTER,
              children: [
                new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: step, font: "Arial", size: 20, bold: true, color: C.white })] }),
              ],
            }),
            new TableCell({
              width: { size: 7960, type: WidthType.DXA },
              borders: allBorders("CCCCCC", 4),
              shading: { fill: i % 2 === 0 ? C.white : "EBF2FA", type: ShadingType.CLEAR },
              margins: { top: 80, bottom: 80, left: 140, right: 140 },
              children: [
                new Paragraph({ spacing: sp(0, 20), children: [new TextRun({ text: name, font: "Arial", size: 22, bold: true, color: C.darkBlue })] }),
                new Paragraph({ spacing: sp(0, 20), children: [new TextRun({ text: module, font: "Courier New", size: 18, color: C.midBlue })] }),
                new Paragraph({ spacing: sp(0, 0), children: [new TextRun({ text: desc, font: "Arial", size: 20, color: C.black })] }),
              ],
            }),
          ],
        })),
      ],
    }),
    blank(),
    pageBreak(),

    h2("5.1  Single-cohort mode"),
    para("In single-cohort mode, the full pipeline runs for one calendar month and writes its own workbook:"),
    blank(),
    code("python main.py --data data/ --cohort-start 2025-10"),
    code("→  output\\Cohort_Oct_2025_retention.xlsx"),
    blank(),
    h2("5.2  All-cohorts batch mode"),
    para("In batch mode, steps 1–4 run per cohort, then the engine concatenates all DataFrames and runs steps 5–6 once to produce a single combined workbook:"),
    blank(),
    code("python main.py --data data/"),
    code("→  output\\All_Cohorts_retention.xlsx"),
    blank(),
    para("The batch mode scans data/ for every monthly folder that contains a .xlsx file (downloading from Azure first for empty folders) and processes each as a separate cohort."),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 6: Outcomes ─────────────────────────────────────────────────────
function section6() {
  return [
    h1("6. Outcome Classification"),
    h2("6.1  Seven outcome categories"),
    makeTable(
      ["Outcome", "Description"],
      [
        [{ text: "Retained/Active", bold: true, bg: C.greenBg }, "Currently on treatment with no documented interruption"],
        [{ text: "Returned to Treatment (RTT)", bold: true, bg: "E2F0D9" }, "Previously interrupted; re-engaged and active again"],
        [{ text: "IIT", bold: true, bg: C.amberBg }, "≥28 days overdue — triggers community tracing (provisional)"],
        [{ text: "Transferred Out", bold: true, bg: "EAF0FB" }, "Documented transfer to another facility with records"],
        [{ text: "Stopped Treatment", bold: true, bg: "FDE9D9" }, "Formally discontinued ART (patient decision or clinical)"],
        [{ text: "Died", bold: true, bg: C.redBg }, "Confirmed death — recorded in RADET with a date"],
        [{ text: "Unknown/Unresolved", bold: true, bg: C.lightGray }, "Cannot be determined — data quality flag only"],
      ],
      [3000, 6360]
    ),
    blank(),
    h2("6.2  Classification priority order"),
    para("The engine applies rules in strict priority order. The first matching rule wins:"),
    blank(),
    numbered("Died / Transferred Out / Stopped Treatment  —  if status date ≤ milestone date"),
    numbered("Returned to Treatment (Active Restart)  —  if status date ≤ milestone date"),
    numbered("28-day IIT rule: days overdue at milestone ≥ 28"),
    numbered("art_status == “IIT” in RADET  →  always IIT (no secondary date condition required)"),
    numbered("Active  →  Retained/Active"),
    numbered("No matching rule  →  Unknown/Unresolved"),
    blank(),
    paraRuns([
      { text: "Key fix in v2.0: ", bold: true, color: C.midBlue },
      { text: "Previously, a patient with " },
      { text: "art_status = IIT", font: "Courier New", size: 20 },
      { text: " required a valid status date to be classified as IIT; if the date was missing the patient fell through to Unknown/Unresolved. This date condition has been removed — any patient with " },
      { text: "art_status = IIT", font: "Courier New", size: 20 },
      { text: " is always classified as IIT." },
    ]),
    blank(),
    h2("6.3  Period-RADET vs baseline classification"),
    para("When a period RADET folder exists and was successfully loaded, the engine uses the patient’s row from that snapshot rather than the baseline:"),
    blank(),
    bullet("Patient found in period RADET  →  classify using period row"),
    bullet("Patient absent from period RADET  →  automatically classified IIT"),
    bullet("Period folder missing or empty  →  fall back to baseline row; prints warning"),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 7: Metrics ───────────────────────────────────────────────────────
function section7() {
  return [
    h1("7. Metrics Computed"),
    makeTable(
      ["Metric", "Formula"],
      [
        ["Crude retention (%)", "Retained ÷ Original cohort size × 100"],
        ["Net retention (%)", "Retained ÷ (Cohort − Transferred Out) × 100"],
        ["Adjusted retention (%)", "Retained ÷ (Net cohort − Confirmed deaths) × 100"],
        ["IIT rate (%)", "IIT ÷ Cohort size × 100"],
        ["Mortality rate (%)", "Confirmed deaths ÷ Cohort size × 100"],
        ["Transfer-out rate (%)", "Transfers-out ÷ Cohort size × 100"],
        ["Unresolved rate (%)", "Unknown/Unresolved ÷ Cohort size × 100  (data quality indicator)"],
        ["VL coverage among retained (%)", "Clients with VL result ÷ Retained × 100"],
        ["VL suppression among tested (%)", "Suppressed (<1,000 c/mL) ÷ Tested × 100"],
        ["Retained & suppressed (%)", "Retained AND suppressed ÷ Cohort size × 100  (composite)"],
      ],
      [3600, 5760]
    ),
    blank(),
    h2("7.1  Colour coding in Excel"),
    makeTable(
      ["Colour", "Retention / Suppression", "IIT / Unresolved rate"],
      [
        [{ text: "Green", bg: C.greenBg, bold: true }, "≥ 85%", "≤ 5%"],
        [{ text: "Amber", bg: C.amberBg, bold: true }, "70 – 84%", "6 – 15%"],
        [{ text: "Red", bg: C.redBg, bold: true }, "< 70%", "> 15%"],
      ],
      [1800, 3780, 3780]
    ),
    blank(),
    para("Colour coding is applied automatically to all retention and alert columns via openpyxl conditional formatting rules.", { color: C.gray }),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 8: Output Workbook ───────────────────────────────────────────────
function section8() {
  return [
    h1("8. Output Workbook"),
    h2("8.1  Single-cohort output"),
    code("output\\Cohort_Oct_2025_retention.xlsx"),
    blank(),
    h2("8.2  All-cohorts combined output"),
    code("output\\All_Cohorts_retention.xlsx"),
    blank(),
    h2("8.3  Sheets in every workbook"),
    makeTable(
      ["Sheet", "Cohort column", "Description"],
      [
        ["Cover", "N/A", "Run metadata, parameters, reference date, colour key"],
        ["Program Summary", "Yes", "One row per State × Facility × Cohort × Milestone — all metrics"],
        ["Facility 3m / 6m / 12m / 24m", "Yes", "Facility breakdown per milestone"],
        ["State Summary", "Yes", "All milestones side-by-side per State × Cohort"],
        ["State 3m / 6m / 12m / 24m", "Yes", "State-level aggregations per milestone"],
        ["Disagg 3m / 6m / 12m / 24m", "Yes", "Sex × PEPFAR age-band breakdown per milestone"],
        ["Client Detail", "Yes", "Full client-level table — direct Power BI source"],
        ["Data Quality", "N/A", "Exception report for excluded records with reason"],
      ],
      [2400, 1400, 5560]
    ),
    blank(),
    paraRuns([
      { text: "Note: ", bold: true },
      { text: "Every sheet carrying numeric data includes a " },
      { text: "Cohort", bold: true },
      { text: " and " },
      { text: "Cohort month", bold: true },
      { text: " column so rows are always unambiguous when multiple cohorts are combined in one workbook." },
    ]),
    blank(),
    h2("8.4  PEPFAR age bands"),
    makeTable(
      ["Band", "Age range"],
      [
        ["<1", "Under 1 year"],
        ["1–4", "1 to 4 years"],
        ["5–9", "5 to 9 years"],
        ["10–14", "10 to 14 years"],
        ["15–19", "15 to 19 years"],
        ["20–24", "20 to 24 years"],
        ["25–29", "25 to 29 years"],
        ["30–34", "30 to 34 years"],
        ["35–39", "35 to 39 years"],
        ["40–44", "40 to 44 years"],
        ["45–49", "45 to 49 years"],
        ["50+", "50 years and above"],
      ],
      [2400, 6960]
    ),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 9: CLI Reference ─────────────────────────────────────────────────
function section9() {
  return [
    h1("9. CLI Reference"),
    h2("9.1  Arguments"),
    makeTable(
      ["Argument", "Required", "Default", "Description"],
      [
        ["--data DIR", "Yes", "—", "Path to the flat monthly data folder (e.g. data/)"],
        ["--cohort-start YYYY-MM", "No", "All cohorts", "Run a single cohort (e.g. 2025-10 for October 2025)"],
        ["--output PATH", "No", "Auto-generated", "Output file path (single-cohort mode only)"],
        ["--ref-date YYYY-MM-DD", "No", "Today", "Override the reference date for “not yet due” logic"],
      ],
      [2200, 1200, 2000, 3960]
    ),
    blank(),
    h2("9.2  Common commands"),
    h3("Single cohort"),
    code("python main.py --data data/ --cohort-start 2025-10"),
    code("→ output\\Cohort_Oct_2025_retention.xlsx"),
    blank(),
    h3("All cohorts combined"),
    code("python main.py --data data/"),
    code("→ output\\All_Cohorts_retention.xlsx"),
    blank(),
    h3("All cohorts with custom reference date"),
    code("python main.py --data data/ --ref-date 2026-03-31"),
    blank(),
    h3("Single cohort with custom output path"),
    code("python main.py --data data/ --cohort-start 2025-10 --output results\\oct2025.xlsx"),
    blank(),
    h2("9.3  Typical console output"),
    code("============================================================"),
    code("  ART Cohort Retention Engine — AHNi BAYCentral v2.0"),
    code("============================================================"),
    code("  Mode       : Single cohort  (Oct 2025)"),
    code("  Data root  : data"),
    code("  Output     : output\\Cohort_Oct_2025_retention.xlsx"),
    code("  Ref date   : 2026-05-25"),
    code("============================================================"),
    code("    [Azure] Downloading  2025-10-31/ACE-1_Combined_RADET-2025-10-31.xlsx"),
    code("            -> data\\oct2025/"),
    code("    [Azure] Done (85.3 MB)"),
    code(""),
    code("  [1/4] Loading & validating RADETs ..."),
    code("        ✓ 547 baseline records | 6,670 exceptions"),
    code("        ✓ 2 period RADET(s) loaded"),
    code("  [2/4] Constructing cohorts ..."),
    code("        ✓ 547 records in cohort window"),
    code("  [3/4] Classifying viral load ..."),
    code("  [4/4] Classifying outcomes ..."),
    code("         3m [period]: 547 due  →  Retained/Active: 518  |  Died: 22"),
    code("         6m [period]: 547 due  →  Retained/Active: 482  |  Died: 28"),
    code("  [5/6] Computing metrics ..."),
    code("  [6/6] Writing workbook ..."),
    code(""),
    code("     3m | n=  547 | Net retention = 95.6% ✓"),
    code("     6m | n=  547 | Net retention = 92.6% ✓"),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 10: Configuration ────────────────────────────────────────────────
function section10() {
  return [
    h1("10. Configuration"),
    para("All constants, thresholds, and column mappings live in a single file: config/settings.py. Edit only this file when adapting to a new fiscal year, a new IIT threshold, or a schema change."),
    blank(),
    h2("10.1  Key settings"),
    makeTable(
      ["Setting", "Default", "Description"],
      [
        ["COHORT_START", "2023-10-01", "First day of the cohort analysis window"],
        ["COHORT_END", "2026-09-30", "Last day of the cohort analysis window"],
        ["MILESTONES", "[3, 6, 12, 24]", "Review points in months"],
        ["IIT_THRESHOLD_DAYS", "28", "Days overdue to classify as IIT"],
        ["VL_SUPPRESSED_THRESHOLD", "1000", "c/mL — below this = suppressed (TX_PVLS)"],
      ],
      [2800, 2000, 4560]
    ),
    blank(),
    h2("10.2  RADET column mapping"),
    para("The engine uses an internal column alias map (COL dict) so it is independent of any schema changes in the RADET export. If column headers change in a new fiscal year, update only the relevant entries in COL:"),
    blank(),
    makeTable(
      ["Internal name", "RADET column header"],
      [
        ["patient_id", "Patient ID"],
        ["state", "State"],
        ["facility", "Facility Name"],
        ["art_start", "ART Start Date (yyyy-mm-dd)"],
        ["last_pickup", "Last Pickup Date (yyyy-mm-dd)"],
        ["arv_months", "Months of ARV Refill"],
        ["art_status", "Current ART Status"],
        ["art_status_date", "Date of Current ART Status"],
        ["vl_result", "Current Viral Load (c/ml)"],
        ["vl_date", "Date of Current Viral Load (yyyy-mm-dd)"],
      ],
      [3000, 6360]
    ),
    blank(),
    h2("10.3  Adding a new fiscal year"),
    numbered("Open config/settings.py"),
    numbered("Update COHORT_START and COHORT_END to cover the new period"),
    numbered("Create the corresponding monthly folders under data/ (the engine will download from Azure automatically if credentials are configured)"),
    numbered("No other code changes are needed"),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 11: Data Quality ─────────────────────────────────────────────────
function section11() {
  return [
    h1("11. Data Quality Checks"),
    para("Records failing validation are routed to the Data Quality sheet in the output workbook rather than silently dropped. This provides full transparency and allows the data team to investigate and correct source data."),
    blank(),
    makeTable(
      ["Check", "Exclusion reason logged"],
      [
        ["Missing Patient ID", "Missing critical field(s)"],
        ["Missing ART start date", "Missing critical field(s)"],
        ["Missing last pickup date", "Missing critical field(s)"],
        ["Missing ARV months", "Missing critical field(s)"],
        ["Missing ART status", "Missing critical field(s)"],
        ["art_status not in recognised set", "Unrecognised ART status"],
        ["art_status == “Invalid - Nonexistent”", "Silently removed (not counted as error)"],
        ["ART start date after reference date", "ART start date in future"],
      ],
      [4000, 5360]
    ),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 12: Project Layout ───────────────────────────────────────────────
function section12() {
  return [
    h1("12. Project File Layout"),
    code("art_cohort_project/"),
    code("  main.py                    ← CLI entry point"),
    code("  .env                       ← Azure credentials (git-ignored)"),
    code("  requirements.txt"),
    code("  README.md"),
    code(""),
    code("  config/"),
    code("    settings.py              ← All constants, thresholds, column maps"),
    code(""),
    code("  engine/"),
    code("    loader.py                ← Step 1: RADET ingestion & validation"),
    code("    cohort.py                ← Step 2: Cohort construction & milestones"),
    code("    vl.py                    ← Step 3: Viral load classification"),
    code("    outcomes.py              ← Step 4: Outcome classification (7 categories)"),
    code("    metrics.py               ← Step 5: Retention metric computation"),
    code("    exporter.py              ← Step 6: Excel workbook generation"),
    code("    blob.py                  ← Azure Blob Storage download helper"),
    code("    utils.py                 ← Shared helpers (dates, age banding)"),
    code(""),
    code("  tests/"),
    code("    test_utils.py"),
    code("    test_outcomes.py"),
    code("    test_metrics.py"),
    code(""),
    code("  data/                      ← Flat monthly RADET folders (xlsx git-ignored)"),
    code("    oct2023/"),
    code("    nov2023/"),
    code("    …"),
    code("    apr2026/"),
    code(""),
    code("  output/                    ← Generated workbooks (git-ignored)"),
    code("  docs/"),
    code("    ARCHITECTURE.md"),
    blank(),
    pageBreak(),
  ];
}

// ─── Section 13: Changelog ────────────────────────────────────────────────────
function section13() {
  return [
    h1("13. Version History"),
    makeTable(
      ["Version", "Date", "Changes"],
      [
        ["v2.0", "May 2026",
          "Flat monthly folder structure (replaces 160 nested subfolders). Azure Blob Storage auto-download. Combined all-cohorts output (All_Cohorts_retention.xlsx). IIT classification fix — removed date condition from art_status=IIT rule. Cohort column on every summary sheet. python-dotenv for credential management."],
        ["v1.1", "Mar 2026",
          "Batch mode: run all cohorts and combine into one workbook. Cohort label added to each summary sheet."],
        ["v1.0", "Oct 2025",
          "Initial release. Single-cohort pipeline with 32 nested cohort folders, 5 period subfolders each."],
      ],
      [900, 1200, 7260]
    ),
    blank(),
    blank(),
    divider(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: sp(120, 0),
      children: [new TextRun({ text: "Achieving Health Nigeria Initiative (AHNi)  |  Strategic Information / MEL Unit  |  ART Cohort Retention Engine v2.0", font: "Arial", size: 18, color: C.gray })],
    }),
  ];
}

// ─── Build and write the document ────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "•",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }, {
          level: 1, format: LevelFormat.BULLET, text: "◦",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1080, hanging: 360 } } },
        }],
      },
      {
        reference: "numbers",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
    ],
  },
  styles: {
    default: {
      document: { run: { font: "Arial", size: 22 } },
    },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: C.darkBlue },
        paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 }
      },
      {
        id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: C.midBlue },
        paragraph: { spacing: { before: 240, after: 80 }, outlineLevel: 1 }
      },
      {
        id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: C.gray },
        paragraph: { spacing: { before: 180, after: 60 }, outlineLevel: 2 }
      },
    ],
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 },
      },
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.midBlue, space: 4 } },
          tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
          children: [
            new TextRun({ text: "ART Cohort Retention Engine  |  AHNi BAYCentral v2.0", font: "Arial", size: 18, color: C.gray }),
            new TextRun({ text: "\t", font: "Arial", size: 18 }),
            new TextRun({ text: "Technical Documentation", font: "Arial", size: 18, color: C.midBlue }),
          ],
        })],
      }),
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          border: { top: { style: BorderStyle.SINGLE, size: 4, color: C.midBlue, space: 4 } },
          tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
          children: [
            new TextRun({ text: "Achieving Health Nigeria Initiative (AHNi)  |  Strategic Information / MEL Unit", font: "Arial", size: 16, color: C.gray }),
            new TextRun({ text: "\tPage ", font: "Arial", size: 16, color: C.gray }),
            new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 16, color: C.gray }),
          ],
        })],
      }),
    },
    children: [
      ...coverPage(),
      ...section1(),
      ...section2(),
      ...section3(),
      ...section4(),
      ...section5(),
      ...section6(),
      ...section7(),
      ...section8(),
      ...section9(),
      ...section10(),
      ...section11(),
      ...section12(),
      ...section13(),
    ],
  }],
});

const outPath = path.join(__dirname, "ART_Cohort_Retention_Engine_Documentation_v2.docx");
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outPath, buf);
  console.log("Done:", outPath);
}).catch(err => {
  console.error("Error:", err);
  process.exit(1);
});
