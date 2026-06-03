/**
 * ART Cohort Retention Engine — Simple Layman Guide
 * Produces: ART_Cohort_Engine_Guide.docx
 */

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, PageBreak, LevelFormat,
  TabStopType, TabStopPosition,
} = require("docx");
const fs = require("fs");
const path = require("path");

// ─── Colors ──────────────────────────────────────────────────────────────────
const C = {
  darkBlue:  "1F497D",
  midBlue:   "2E75B6",
  lightBlue: "BDD7EE",
  paleBlue:  "DDEEFF",
  teal:      "17787A",
  paleTeal:  "D6EEEE",
  green:     "375623",
  greenBg:   "C6EFCE",
  paleGreen: "E2F0D9",
  amber:     "7F6000",
  amberBg:   "FFEB9C",
  red:       "9C0006",
  redBg:     "FFC7CE",
  orange:    "C55A11",
  orangeBg:  "FCE4D6",
  purple:    "7030A0",
  purpleBg:  "E2D9F3",
  white:     "FFFFFF",
  black:     "000000",
  darkGray:  "404040",
  gray:      "595959",
  lightGray: "F5F5F5",
  midGray:   "D9D9D9",
};

const sp = (before = 0, after = 0) => ({ before, after });
const allBorders = (color = "CCCCCC", size = 4) => ({
  top:    { style: BorderStyle.SINGLE, size, color },
  bottom: { style: BorderStyle.SINGLE, size, color },
  left:   { style: BorderStyle.SINGLE, size, color },
  right:  { style: BorderStyle.SINGLE, size, color },
});
const noBorders = () => ({
  top:    { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left:   { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right:  { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
});

// ─── Text helpers ─────────────────────────────────────────────────────────────
const h1 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_1,
  spacing: sp(400, 120),
  border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: C.midBlue, space: 4 } },
  children: [new TextRun({ text, font: "Arial", size: 36, bold: true, color: C.darkBlue })],
});

const h2 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_2,
  spacing: sp(280, 80),
  children: [new TextRun({ text, font: "Arial", size: 28, bold: true, color: C.midBlue })],
});

const h3 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_3,
  spacing: sp(200, 60),
  children: [new TextRun({ text, font: "Arial", size: 24, bold: true, color: C.darkGray })],
});

const para = (text, opts = {}) => new Paragraph({
  spacing: sp(60, 100),
  children: [new TextRun({ text, font: "Arial", size: 22, color: C.darkGray, ...opts })],
});

const paraRuns = (runs) => new Paragraph({
  spacing: sp(60, 100),
  children: runs.map(r => new TextRun({ font: "Arial", size: 22, color: C.darkGray, ...r })),
});

const bullet = (text, sub = false) => new Paragraph({
  numbering: { reference: sub ? "bullets2" : "bullets", level: 0 },
  spacing: sp(40, 40),
  children: [new TextRun({ text, font: "Arial", size: 22, color: C.darkGray })],
});

const blank = () => new Paragraph({ children: [new TextRun("")], spacing: sp(0, 0) });
const pageBreak = () => new Paragraph({ children: [new PageBreak()] });

// ─── Box helper (colored box with title + body text) ─────────────────────────
const infoBox = (title, bodyLines, bgColor, titleColor = C.white) => {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [
      new TableRow({ children: [new TableCell({
        width: { size: 9360, type: WidthType.DXA },
        borders: noBorders(),
        shading: { fill: bgColor, type: ShadingType.CLEAR },
        margins: { top: 160, bottom: 160, left: 240, right: 240 },
        children: [
          new Paragraph({
            spacing: sp(0, 60),
            children: [new TextRun({ text: title, font: "Arial", size: 24, bold: true, color: titleColor })],
          }),
          ...bodyLines.map(line => new Paragraph({
            spacing: sp(0, 30),
            children: [new TextRun({ text: line, font: "Arial", size: 21, color: titleColor })],
          })),
        ],
      })] }),
    ],
  });
};

// ─── Flow box (single colored box used in diagram) ───────────────────────────
const flowBox = (number, title, desc, bgColor, textColor = C.white, width = 9360) =>
  new Table({
    width: { size: width, type: WidthType.DXA },
    columnWidths: [width],
    rows: [new TableRow({ children: [new TableCell({
      width: { size: width, type: WidthType.DXA },
      borders: noBorders(),
      shading: { fill: bgColor, type: ShadingType.CLEAR },
      margins: { top: 140, bottom: 140, left: 220, right: 220 },
      verticalAlign: VerticalAlign.CENTER,
      children: [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: sp(0, 40),
          children: [new TextRun({ text: number ? ("STEP " + number) : "", font: "Arial", size: 17, bold: true, color: textColor })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: sp(0, 30),
          children: [new TextRun({ text: title, font: "Arial", size: 24, bold: true, color: textColor })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: sp(0, 0),
          children: [new TextRun({ text: desc, font: "Arial", size: 19, color: textColor })],
        }),
      ],
    })] })],
  });

const arrow = () => new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: sp(40, 40),
  children: [new TextRun({ text: "v", font: "Arial", size: 36, bold: true, color: C.midGray })],
});

// ─── Simple 2-col table ───────────────────────────────────────────────────────
const simpleTable = (headers, rows, widths) => new Table({
  width: { size: widths.reduce((a,b)=>a+b,0), type: WidthType.DXA },
  columnWidths: widths,
  rows: [
    new TableRow({
      tableHeader: true,
      children: headers.map((h, i) => new TableCell({
        width: { size: widths[i], type: WidthType.DXA },
        borders: allBorders(C.midBlue, 6),
        shading: { fill: C.darkBlue, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 140, right: 140 },
        children: [new Paragraph({ children: [new TextRun({ text: h, font: "Arial", size: 20, bold: true, color: C.white })] })],
      })),
    }),
    ...rows.map((row, ri) => new TableRow({
      children: row.map((cell, ci) => new TableCell({
        width: { size: widths[ci], type: WidthType.DXA },
        borders: allBorders("CCCCCC", 4),
        shading: { fill: ri % 2 === 0 ? C.white : "EBF3FB", type: ShadingType.CLEAR },
        margins: { top: 70, bottom: 70, left: 140, right: 140 },
        children: [new Paragraph({ children: [new TextRun({ text: cell, font: "Arial", size: 20, color: C.darkGray })] })],
      })),
    })),
  ],
});

// ─── Outcome row helper ───────────────────────────────────────────────────────
const outcomeRow = (label, desc, bg, textColor = C.darkGray) => new TableRow({
  children: [
    new TableCell({
      width: { size: 2600, type: WidthType.DXA },
      borders: allBorders("CCCCCC", 4),
      shading: { fill: bg, type: ShadingType.CLEAR },
      margins: { top: 80, bottom: 80, left: 140, right: 140 },
      children: [new Paragraph({ children: [new TextRun({ text: label, font: "Arial", size: 20, bold: true, color: textColor })] })],
    }),
    new TableCell({
      width: { size: 6760, type: WidthType.DXA },
      borders: allBorders("CCCCCC", 4),
      shading: { fill: C.white, type: ShadingType.CLEAR },
      margins: { top: 80, bottom: 80, left: 140, right: 140 },
      children: [new Paragraph({ children: [new TextRun({ text: desc, font: "Arial", size: 20, color: C.darkGray })] })],
    }),
  ],
});

// =============================================================================
// COVER PAGE
// =============================================================================
const coverPage = () => [
  blank(), blank(), blank(),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: sp(0, 80),
    children: [new TextRun({ text: "ART COHORT RETENTION ENGINE", font: "Arial", size: 64, bold: true, color: C.darkBlue })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: sp(0, 60),
    children: [new TextRun({ text: "A Simple Guide to Understanding the System", font: "Arial", size: 30, color: C.midBlue })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    border: { bottom: { style: BorderStyle.SINGLE, size: 16, color: C.lightBlue, space: 6 } },
    spacing: sp(0, 300),
    children: [new TextRun("")],
  }),
  blank(),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: sp(0, 40),
    children: [new TextRun({ text: "AHNi / ACE-1 Project", font: "Arial", size: 28, bold: true, color: C.gray })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: sp(0, 40),
    children: [new TextRun({ text: "Achieving Health Nigeria Initiative", font: "Arial", size: 24, color: C.gray })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: sp(0, 40),
    children: [new TextRun({ text: "Strategic Information / MEL Unit", font: "Arial", size: 24, color: C.gray })],
  }),
  blank(),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: sp(80, 0),
    children: [new TextRun({ text: "May 2026", font: "Arial", size: 22, color: C.gray })],
  }),
  pageBreak(),
];

// =============================================================================
// SECTION 1 — What does this system do?
// =============================================================================
const section1 = () => [
  h1("1. What Does This System Do?"),
  para("The ART Cohort Retention Engine is a computer programme that automatically tracks HIV patients across Nigeria who are on antiretroviral treatment (ART)."),
  blank(),
  para("Every month, each clinic produces a report called a RADET — a list of all their HIV patients and their current status. This system reads those reports, groups patients into monthly batches (called cohorts), and checks on each patient at four points in time:"),
  blank(),
  simpleTable(
    ["Check-up point", "When it happens"],
    [
      ["3 months",  "3 months after the patient started ART"],
      ["6 months",  "6 months after the patient started ART"],
      ["12 months", "12 months after the patient started ART"],
      ["24 months", "24 months after the patient started ART"],
    ],
    [3600, 5760]
  ),
  blank(),
  para("At each check-up point the system asks: What happened to this patient? Are they still on treatment? Did they stop coming? Did they transfer to another clinic? The answers are then compiled into a report that programme managers and government can use to measure how well clinics are keeping patients on treatment."),
  blank(),
  infoBox(
    "Why this matters",
    [
      "Keeping HIV patients on treatment (retention) is one of the most important measures of programme success.",
      "PEPFAR and the Nigerian government require regular retention reports.",
      "Without this system, pulling these reports would take weeks of manual work across hundreds of clinics.",
    ],
    C.darkBlue
  ),
  blank(),
  pageBreak(),
];

// =============================================================================
// SECTION 2 — Key terms explained simply
// =============================================================================
const section2 = () => [
  h1("2. Key Terms — Plain English"),
  blank(),
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [2400, 6960],
    rows: [
      new TableRow({ tableHeader: true, children: [
        new TableCell({ width:{size:2400,type:WidthType.DXA}, borders:allBorders(C.midBlue,6), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140},
          children:[new Paragraph({children:[new TextRun({text:"Term",font:"Arial",size:22,bold:true,color:C.white})]})] }),
        new TableCell({ width:{size:6960,type:WidthType.DXA}, borders:allBorders(C.midBlue,6), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140},
          children:[new Paragraph({children:[new TextRun({text:"What it means",font:"Arial",size:22,bold:true,color:C.white})]})] }),
      ]}),
      ...[
        ["RADET", "A monthly Excel file produced by each clinic listing every HIV patient and their current status. It stands for Routine ART Data Export Tool."],
        ["Cohort", "A group of patients who all started HIV treatment in the same calendar month. For example, all patients who started in October 2025 form the 'October 2025 cohort'."],
        ["Baseline", "The RADET file from the same month the cohort started. This is the starting list of patients — the denominator."],
        ["Milestone", "A scheduled check-up point: 3 months, 6 months, 12 months, or 24 months after the cohort started."],
        ["Period RADET", "The RADET file taken at a milestone point. Used to find out what happened to each patient since they started."],
        ["Retention", "The percentage of patients who are still actively on treatment at a given milestone."],
        ["IIT", "Interrupted Treatment — a patient who has not collected their medicines for 28 or more days past their due date. This triggers outreach and tracing."],
        ["Azure Blob", "A secure cloud storage area (Microsoft Azure) where the combined RADET files and the final report are stored."],
        ["VL / Viral Load", "A blood test that measures how much HIV virus is in a patient's blood. A low result (below 1,000 copies) means treatment is working well."],
      ].map(([term, def], i) => new TableRow({ children: [
        new TableCell({ width:{size:2400,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:i%2===0?C.lightBlue:"EBF3FB",type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140},
          children:[new Paragraph({children:[new TextRun({text:term,font:"Arial",size:20,bold:true,color:C.darkBlue})]})] }),
        new TableCell({ width:{size:6960,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:i%2===0?C.white:"EBF3FB",type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140},
          children:[new Paragraph({children:[new TextRun({text:def,font:"Arial",size:20,color:C.darkGray})]})] }),
      ]})),
    ],
  }),
  blank(),
  pageBreak(),
];

// =============================================================================
// SECTION 3 — How it works (diagram)
// =============================================================================
const section3 = () => [
  h1("3. How It Works — Step by Step"),
  para("When you run the system it goes through six steps automatically. Here is the full picture:"),
  blank(),

  // ── DIAGRAM ──────────────────────────────────────────────────────────────
  // Top: Input
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [4440, 480, 4440],
    rows: [new TableRow({ children: [
      new TableCell({
        width:{size:4440,type:WidthType.DXA}, borders:noBorders(),
        shading:{fill:C.teal,type:ShadingType.CLEAR}, margins:{top:140,bottom:140,left:200,right:200},
        verticalAlign: VerticalAlign.CENTER,
        children:[
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,30), children:[new TextRun({text:"AZURE BLOB STORAGE",font:"Arial",size:17,bold:true,color:C.white})]}),
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"combine-radets-xls",font:"Arial",size:20,bold:true,color:C.white})]}),
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"Monthly RADET files stored here",font:"Arial",size:18,color:C.white})]}),
        ],
      }),
      new TableCell({ width:{size:480,type:WidthType.DXA}, borders:noBorders(), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:0,bottom:0,left:0,right:0},
        verticalAlign:VerticalAlign.CENTER,
        children:[new Paragraph({alignment:AlignmentType.CENTER, children:[new TextRun({text:"-->",font:"Arial",size:28,bold:true,color:C.midGray})]})] }),
      new TableCell({
        width:{size:4440,type:WidthType.DXA}, borders:noBorders(),
        shading:{fill:C.midBlue,type:ShadingType.CLEAR}, margins:{top:140,bottom:140,left:200,right:200},
        verticalAlign: VerticalAlign.CENTER,
        children:[
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,30), children:[new TextRun({text:"LOCAL DATA FOLDER",font:"Arial",size:17,bold:true,color:C.white})]}),
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"data/oct2025/  data/jan2026/",font:"Arial",size:19,bold:true,color:C.white})]}),
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"Downloaded automatically if empty",font:"Arial",size:18,color:C.white})]}),
        ],
      }),
    ]})],
  }),
  arrow(),

  // Steps 1-6 as stacked boxes
  flowBox("1", "Read & Check the RADET Files", "Load all patient data. Remove records with missing information.", "1F497D"),
  arrow(),
  flowBox("2", "Build the Cohort", "Find all patients who started treatment in the target month.", "2E75B6"),
  arrow(),
  flowBox("3", "Check Viral Load", "Record which patients have a recent viral load test and whether it is suppressed.", "17787A"),
  arrow(),
  flowBox("4", "Classify Outcomes", "For each patient, at each milestone, assign one of 7 outcomes (see Section 5).", "375623"),
  arrow(),
  flowBox("5", "Calculate Retention Figures", "Add up the numbers: how many retained, how many IIT, how many died, etc.", "7030A0"),
  arrow(),
  flowBox("6", "Write the Excel Report", "Generate the final multi-sheet workbook with colour-coded tables.", "C55A11"),
  arrow(),

  // Bottom: Output
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [4440, 480, 4440],
    rows: [new TableRow({ children: [
      new TableCell({
        width:{size:4440,type:WidthType.DXA}, borders:noBorders(),
        shading:{fill:"375623",type:ShadingType.CLEAR}, margins:{top:140,bottom:140,left:200,right:200},
        verticalAlign: VerticalAlign.CENTER,
        children:[
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,30), children:[new TextRun({text:"OUTPUT FILE (LOCAL)",font:"Arial",size:17,bold:true,color:C.white})]}),
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"All_Cohorts_retention.xlsx",font:"Arial",size:19,bold:true,color:C.white})]}),
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"Saved to your output/ folder",font:"Arial",size:18,color:C.white})]}),
        ],
      }),
      new TableCell({ width:{size:480,type:WidthType.DXA}, borders:noBorders(), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:0,bottom:0,left:0,right:0},
        verticalAlign:VerticalAlign.CENTER,
        children:[new Paragraph({alignment:AlignmentType.CENTER, children:[new TextRun({text:"-->",font:"Arial",size:28,bold:true,color:C.midGray})]})] }),
      new TableCell({
        width:{size:4440,type:WidthType.DXA}, borders:noBorders(),
        shading:{fill:C.teal,type:ShadingType.CLEAR}, margins:{top:140,bottom:140,left:200,right:200},
        verticalAlign: VerticalAlign.CENTER,
        children:[
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,30), children:[new TextRun({text:"AZURE BLOB STORAGE",font:"Arial",size:17,bold:true,color:C.white})]}),
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"art-cohort-retention-analysis",font:"Arial",size:18,bold:true,color:C.white})]}),
          new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"Uploaded automatically — always replaced",font:"Arial",size:18,color:C.white})]}),
        ],
      }),
    ]})],
  }),

  blank(),
  blank(),
  pageBreak(),
];

// =============================================================================
// SECTION 4 — The folder system (full detail)
// =============================================================================
const section4 = () => [
  h1("4. How Files Are Organised"),

  // ── 4a Old way ──────────────────────────────────────────────────────────────
  h2("The Old Way — too complicated"),
  para("Before version 2.0, every cohort had its own folder and inside it were 5 more subfolders — one for the starting list of patients and one for each milestone check-up. With 32 cohorts that meant 160 folders total, and the same RADET file was copied and pasted into multiple cohort folders — wasting storage and making updates difficult."),
  blank(),

  // Old structure box
  new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [9360],
    rows: [new TableRow({ children: [new TableCell({
      width:{size:9360,type:WidthType.DXA}, borders:allBorders("CCCCCC",4),
      shading:{fill:"FFF0F0",type:ShadingType.CLEAR}, margins:{top:140,bottom:140,left:240,right:240},
      children:[
        new Paragraph({spacing:sp(0,50), children:[new TextRun({text:"data/  (OLD structure — 160 folders)",font:"Courier New",size:19,bold:true,color:C.red})]}),
        ...["  Cohort Oct 2023/","    baseline/    <- Oct 2023 RADET","    jan2024/     <- 3-month review","    apr2024/     <- 6-month review","    oct2024/     <- 12-month review","    oct2025/     <- 24-month review","  Cohort Nov 2023/","    baseline/    <- Nov 2023 RADET (separate copy!)","    feb2024/     <- 3-month review","    ...          <- and so on x 32 cohorts"]
          .map(l => new Paragraph({spacing:sp(0,18), children:[new TextRun({text:l,font:"Courier New",size:18,color:C.darkGray})]})),
      ],
    })] }),],
  }),
  blank(),

  // ── 4b New way ───────────────────────────────────────────────────────────────
  h2("The New Way — one folder per month"),
  para("Now there is just one folder for each calendar month. The folder name is the 3-letter month abbreviation followed by the 4-digit year. Each folder holds the RADET file for that month and nothing else."),
  blank(),

  new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [9360],
    rows: [new TableRow({ children: [new TableCell({
      width:{size:9360,type:WidthType.DXA}, borders:allBorders(C.midBlue,6),
      shading:{fill:"F0F4FA",type:ShadingType.CLEAR}, margins:{top:160,bottom:160,left:240,right:240},
      children:[
        new Paragraph({spacing:sp(0,60), children:[new TextRun({text:"data/   (NEW structure — one folder per month)",font:"Courier New",size:19,bold:true,color:C.darkBlue})]}),
        ...[
          ["oct2023/", "October 2023 RADET"],
          ["nov2023/", "November 2023 RADET"],
          ["dec2023/", "December 2023 RADET"],
          ["jan2024/", "January 2024 RADET"],
          ["...",      "one folder for every month in between"],
          ["oct2025/", "October 2025 RADET  (~200,000 patient records)"],
          ["nov2025/", "November 2025 RADET"],
          ["dec2025/", "December 2025 RADET"],
          ["jan2026/", "January 2026 RADET"],
          ["feb2026/", "February 2026 RADET"],
          ["mar2026/", "March 2026 RADET"],
          ["apr2026/", "April 2026 RADET"],
        ].map(([folder, note]) => new Paragraph({
          spacing:sp(0,28),
          children:[
            new TextRun({text:"    " + folder.padEnd(14), font:"Courier New", size:19, bold:true, color:C.midBlue}),
            new TextRun({text:"  <--  " + note, font:"Arial", size:19, color:C.gray}),
          ],
        })),
      ],
    })] }),],
  }),
  blank(),

  // ── 4c How engine resolves folders ───────────────────────────────────────────
  h2("How the engine knows which folder to use"),
  para("You never tell the engine which folders to open. You only tell it which cohort month to run. The engine then works out all the folder names automatically using a simple formula:"),
  blank(),
  infoBox(
    "The formula",
    [
      "Folder name  =  (cohort start month)  +  (milestone months)",
      " ",
      "Example: October 2025 cohort",
      "  Baseline  =  Oct 2025 + 0 months  =  oct2025/",
      "  3 months  =  Oct 2025 + 3 months  =  jan2026/",
      "  6 months  =  Oct 2025 + 6 months  =  apr2026/",
      "  12 months =  Oct 2025 + 12 months =  oct2026/",
      "  24 months =  Oct 2025 + 24 months =  oct2027/",
    ],
    C.darkBlue
  ),
  blank(),
  para("Here is a full example for four different cohorts to show how it works:"),
  blank(),
  simpleTable(
    ["Cohort start", "Baseline folder", "3m folder", "6m folder", "12m folder", "24m folder"],
    [
      ["Oct 2025", "oct2025/", "jan2026/", "apr2026/", "oct2026/", "oct2027/"],
      ["Nov 2025", "nov2025/", "feb2026/", "may2026/", "nov2026/", "nov2027/"],
      ["Jan 2026", "jan2026/", "apr2026/", "jul2026/", "jan2027/", "jan2028/"],
      ["Feb 2026", "feb2026/", "may2026/", "aug2026/", "feb2027/", "feb2028/"],
    ],
    [1680, 1500, 1340, 1340, 1340, 1360]
  ),
  blank(),

  // ── 4d One file, many cohorts ─────────────────────────────────────────────────
  h2("The clever part — one file serves many cohorts"),
  para("Because all cohorts share the same monthly folders, the same RADET file is used by multiple cohorts at the same time — each cohort treating it as a different milestone. The file is downloaded only once and never duplicated."),
  blank(),
  para("For example, what does jan2026/ mean to different cohorts?"),
  blank(),
  simpleTable(
    ["Cohort", "What jan2026/ is to them", "Why"],
    [
      ["October 2025 cohort",  "3-month review",  "Oct 2025 + 3 months = Jan 2026"],
      ["July 2025 cohort",     "6-month review",  "Jul 2025 + 6 months = Jan 2026"],
      ["January 2025 cohort",  "12-month review", "Jan 2025 + 12 months = Jan 2026"],
      ["January 2024 cohort",  "24-month review", "Jan 2024 + 24 months = Jan 2026"],
    ],
    [2600, 2200, 4560]
  ),
  blank(),
  para("And what does oct2025/ mean to different cohorts?"),
  blank(),
  simpleTable(
    ["Cohort", "What oct2025/ is to them"],
    [
      ["October 2025 cohort", "Baseline — the starting list, filtered to Oct 2025 starters only"],
      ["July 2025 cohort",    "3-month review — all patients loaded, each one looked up"],
      ["April 2025 cohort",   "6-month review"],
      ["October 2024 cohort", "12-month review"],
      ["October 2023 cohort", "24-month review"],
    ],
    [2800, 6560]
  ),
  blank(),

  // ── 4e Baseline vs period use ─────────────────────────────────────────────────
  h2("How a folder is read differently depending on its role"),
  blank(),
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [1400, 3980, 3980],
    rows: [
      new TableRow({ tableHeader: true, children: [
        new TableCell({ width:{size:1400,type:WidthType.DXA}, borders:allBorders(C.midBlue,6), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"Role",font:"Arial",size:20,bold:true,color:C.white})]})] }),
        new TableCell({ width:{size:3980,type:WidthType.DXA}, borders:allBorders(C.midBlue,6), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"Used as BASELINE",font:"Arial",size:20,bold:true,color:C.white})]})] }),
        new TableCell({ width:{size:3980,type:WidthType.DXA}, borders:allBorders(C.midBlue,6), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"Used as PERIOD REVIEW",font:"Arial",size:20,bold:true,color:C.white})]})] }),
      ]}),
      new TableRow({ children: [
        new TableCell({ width:{size:1400,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.lightGray,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"What is loaded",font:"Arial",size:20,bold:true,color:C.darkGray})]})] }),
        new TableCell({ width:{size:3980,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"All rows from the file (~200,000 records)",font:"Arial",size:20,color:C.darkGray})]})] }),
        new TableCell({ width:{size:3980,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:"EBF3FB",type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"All rows from the file (~200,000 records)",font:"Arial",size:20,color:C.darkGray})]})] }),
      ]}),
      new TableRow({ children: [
        new TableCell({ width:{size:1400,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.lightGray,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"Then what?",font:"Arial",size:20,bold:true,color:C.darkGray})]})] }),
        new TableCell({ width:{size:3980,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"FILTERED down to only patients whose ART start date falls in the cohort month. Result: ~400-600 patients. These become the cohort.",font:"Arial",size:20,color:C.darkGray})]})] }),
        new TableCell({ width:{size:3980,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:"EBF3FB",type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"A lookup table is built: Patient ID -> patient status. The engine uses this to find each cohort member's status at this milestone point.",font:"Arial",size:20,color:C.darkGray})]})] }),
      ]}),
      new TableRow({ children: [
        new TableCell({ width:{size:1400,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.lightGray,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"Example",font:"Arial",size:20,bold:true,color:C.darkGray})]})] }),
        new TableCell({ width:{size:3980,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"oct2025/ has 197,000 rows. Only 547 started ART in Oct 2025. Those 547 become the Oct 2025 cohort.",font:"Arial",size:20,color:C.darkGray})]})] }),
        new TableCell({ width:{size:3980,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:"EBF3FB",type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:120,right:120},
          children:[new Paragraph({children:[new TextRun({text:"jan2026/ has 211,000 rows. Engine looks up each of the 547 Oct 2025 cohort members to find their Jan 2026 status.",font:"Arial",size:20,color:C.darkGray})]})] }),
      ]}),
    ],
  }),
  blank(),

  // ── 4f Empty folder ───────────────────────────────────────────────────────────
  h2("What happens when a folder is empty?"),
  para("The engine handles missing files gracefully in three steps:"),
  blank(),
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [800, 8560],
    rows: [
      ...[
        ["1", C.midBlue,  "Check locally",   "The engine looks in the folder for any .xlsx file. If it finds one, it uses it straight away and nothing else happens."],
        ["2", C.teal,     "Try Azure",        "If the folder is empty, the engine automatically connects to Azure Blob Storage and tries to download the end-of-month RADET for that month. For example, for oct2026/ it downloads the file dated 2026-10-31. No action needed from you."],
        ["3", C.orange,   "Skip gracefully",  "If Azure also has no file (because the month is still in the future), the engine prints a warning and marks that milestone as 'Not yet due' for all patients. It never guesses or fills in old data."],
      ].map(([num, color, title, desc], i) => new TableRow({ children: [
        new TableCell({ width:{size:800,type:WidthType.DXA}, borders:allBorders(color,6), shading:{fill:color,type:ShadingType.CLEAR}, margins:{top:100,bottom:100,left:80,right:80},
          verticalAlign:VerticalAlign.CENTER,
          children:[new Paragraph({alignment:AlignmentType.CENTER, children:[new TextRun({text:num,font:"Arial",size:28,bold:true,color:C.white})]})] }),
        new TableCell({ width:{size:8560,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:i%2===0?C.white:"EBF3FB",type:ShadingType.CLEAR}, margins:{top:100,bottom:100,left:160,right:160},
          children:[
            new Paragraph({spacing:sp(0,30), children:[new TextRun({text:title,font:"Arial",size:21,bold:true,color:color})]}),
            new Paragraph({spacing:sp(0,0), children:[new TextRun({text:desc,font:"Arial",size:20,color:C.darkGray})]}),
          ]}),
      ]})),
    ],
  }),
  blank(),
  para("Console message when a folder is empty and Azure has no file:"),
  blank(),
  new Table({
    width:{size:9360,type:WidthType.DXA}, columnWidths:[9360],
    rows:[new TableRow({children:[new TableCell({
      width:{size:9360,type:WidthType.DXA}, borders:allBorders(C.midBlue,6),
      shading:{fill:"F0F4FA",type:ShadingType.CLEAR}, margins:{top:120,bottom:120,left:220,right:220},
      children:[
        new Paragraph({spacing:sp(0,20), children:[new TextRun({text:"  [!] oct2026/ empty -- 12m milestone will use baseline status",font:"Courier New",size:18,color:C.red})]}),
        new Paragraph({spacing:sp(0,20), children:[new TextRun({text:"  [!] oct2027/ empty -- 24m milestone will use baseline status",font:"Courier New",size:18,color:C.red})]}),
        new Paragraph({spacing:sp(0,0), children:[new TextRun({text:"  12m: no clients due yet",font:"Courier New",size:18,color:C.gray})]}),
        new Paragraph({spacing:sp(0,0), children:[new TextRun({text:"  24m: no clients due yet",font:"Courier New",size:18,color:C.gray})]}),
      ],
    })]})],
  }),
  blank(),

  // ── 4g Multiple facilities ────────────────────────────────────────────────────
  h2("What if there are multiple facilities?"),
  para("Simply drop multiple .xlsx files into the same monthly folder. The engine reads all of them and merges them automatically. No extra setup needed."),
  blank(),
  new Table({
    width:{size:9360,type:WidthType.DXA}, columnWidths:[9360],
    rows:[new TableRow({children:[new TableCell({
      width:{size:9360,type:WidthType.DXA}, borders:allBorders(C.midBlue,6),
      shading:{fill:"F0F4FA",type:ShadingType.CLEAR}, margins:{top:140,bottom:140,left:240,right:240},
      children:[
        new Paragraph({spacing:sp(0,50), children:[new TextRun({text:"oct2025/",font:"Courier New",size:19,bold:true,color:C.darkBlue})]}),
        ...["  FacilityA_RADET_Oct2025.xlsx    <- 45,000 rows","  FacilityB_RADET_Oct2025.xlsx    <- 38,000 rows","  FacilityC_RADET_Oct2025.xlsx    <- 22,000 rows","  ------------------------------------------------","  Merged total: 105,000 rows","  Filtered to cohort starters: ~500 patients"]
          .map((l,i) => new Paragraph({spacing:sp(0,20), children:[new TextRun({text:l,font:"Courier New",size:18,color:i<3?C.midBlue:C.gray})]})),
      ],
    })]})],
  }),
  blank(),
  para("The Facility Name column in every row tells the engine which clinic each patient belongs to. The final report still shows results separately per facility."),
  blank(),
  pageBreak(),
];

// =============================================================================
// SECTION 5 — Outcomes explained
// =============================================================================
const section5 = () => [
  h1("5. What Can Happen to a Patient?"),
  para("At each milestone check-up, every patient in the cohort is placed into exactly one of these seven categories:"),
  blank(),
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [2600, 6760],
    rows: [
      new TableRow({ tableHeader: true, children: [
        new TableCell({ width:{size:2600,type:WidthType.DXA}, borders:allBorders(C.midBlue,6), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140},
          children:[new Paragraph({children:[new TextRun({text:"Outcome",font:"Arial",size:20,bold:true,color:C.white})]})] }),
        new TableCell({ width:{size:6760,type:WidthType.DXA}, borders:allBorders(C.midBlue,6), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140},
          children:[new Paragraph({children:[new TextRun({text:"What it means",font:"Arial",size:20,bold:true,color:C.white})]})] }),
      ]}),
      outcomeRow("Retained / Active", "The patient is still coming to the clinic and collecting their medicines on time. This is the desired outcome.", C.greenBg, C.green),
      outcomeRow("Returned to Treatment", "The patient missed appointments for a while but has come back and is now active again.", C.paleGreen, C.green),
      outcomeRow("IIT (Interrupted Treatment)", "The patient has not collected medicines for 28 or more days past their due date. The clinic will try to trace them.", C.amberBg, C.amber),
      outcomeRow("Transferred Out", "The patient moved to another clinic and their records were officially transferred.", C.lightBlue, C.darkBlue),
      outcomeRow("Stopped Treatment", "The patient formally decided to stop taking their HIV medicines.", C.orangeBg, C.orange),
      outcomeRow("Died", "The patient has passed away. This is confirmed in the clinic records.", C.redBg, C.red),
      outcomeRow("Unknown / Unresolved", "The system cannot determine the patient's status. This is a data quality flag — the data team needs to investigate.", C.lightGray, C.darkGray),
    ],
  }),
  blank(),
  infoBox(
    "Important rule about IIT",
    [
      "A patient is automatically counted as IIT if they are absent from the period RADET file — meaning the clinic has no record of them attending.",
      "A patient is also counted as IIT if their RADET record shows IIT status, with no extra checks required.",
    ],
    C.amber, C.darkGray
  ),
  blank(),
  pageBreak(),
];

// =============================================================================
// SECTION 6 — The report
// =============================================================================
const section6 = () => [
  h1("6. What the Report Looks Like"),
  para("The final output is a single Excel file: All_Cohorts_retention.xlsx. It contains multiple sheets, each showing a different view of the data."),
  blank(),
  simpleTable(
    ["Sheet name", "What you will find there"],
    [
      ["Cover",            "A summary of when the report was run and what settings were used"],
      ["Program Summary",  "The main results table: one row per state, facility, cohort and milestone"],
      ["Facility 3m / 6m / 12m / 24m", "Retention broken down by individual facility at each milestone"],
      ["State Summary",    "Retention figures grouped by state across all milestones"],
      ["Disagg 3m / 6m ...", "Breakdown by sex and age group (e.g. females aged 25-29)"],
      ["Client Detail",   "Full list of every patient with their individual outcome — for deep analysis"],
      ["Data Quality",    "List of records that were excluded and why — for the data team to review"],
    ],
    [3200, 6160]
  ),
  blank(),
  h2("Colour coding"),
  para("Every retention percentage in the report is automatically colour-coded so you can spot problems at a glance:"),
  blank(),
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [1400, 4000, 3960],
    rows: [
      new TableRow({ tableHeader: true, children: [
        new TableCell({ width:{size:1400,type:WidthType.DXA}, borders:allBorders(C.midBlue,6), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"Colour",font:"Arial",size:20,bold:true,color:C.white})]})] }),
        new TableCell({ width:{size:4000,type:WidthType.DXA}, borders:allBorders(C.midBlue,6), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"Retention / Suppression",font:"Arial",size:20,bold:true,color:C.white})]})] }),
        new TableCell({ width:{size:3960,type:WidthType.DXA}, borders:allBorders(C.midBlue,6), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"IIT / Unresolved rate",font:"Arial",size:20,bold:true,color:C.white})]})] }),
      ]}),
      new TableRow({ children: [
        new TableCell({ width:{size:1400,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.greenBg,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"Green",font:"Arial",size:20,bold:true,color:C.green})]})] }),
        new TableCell({ width:{size:4000,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"85% or above — on target",font:"Arial",size:20,color:C.darkGray})]})] }),
        new TableCell({ width:{size:3960,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"5% or below — acceptable",font:"Arial",size:20,color:C.darkGray})]})] }),
      ]}),
      new TableRow({ children: [
        new TableCell({ width:{size:1400,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.amberBg,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"Amber",font:"Arial",size:20,bold:true,color:C.amber})]})] }),
        new TableCell({ width:{size:4000,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:"EBF3FB",type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"70% to 84% — needs attention",font:"Arial",size:20,color:C.darkGray})]})] }),
        new TableCell({ width:{size:3960,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:"EBF3FB",type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"6% to 15% — watch closely",font:"Arial",size:20,color:C.darkGray})]})] }),
      ]}),
      new TableRow({ children: [
        new TableCell({ width:{size:1400,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.redBg,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"Red",font:"Arial",size:20,bold:true,color:C.red})]})] }),
        new TableCell({ width:{size:4000,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"Below 70% — urgent action needed",font:"Arial",size:20,color:C.darkGray})]})] }),
        new TableCell({ width:{size:3960,type:WidthType.DXA}, borders:allBorders("CCCCCC",4), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:80,bottom:80,left:140,right:140}, children:[new Paragraph({children:[new TextRun({text:"Above 15% — high concern",font:"Arial",size:20,color:C.darkGray})]})] }),
      ]}),
    ],
  }),
  blank(),
  pageBreak(),
];

// =============================================================================
// SECTION 7 — How to run it
// =============================================================================
const section7 = () => [
  h1("7. How to Run the System"),
  para("Open a command prompt (terminal) in the project folder and type one of the following commands:"),
  blank(),
  infoBox(
    "Run ALL cohorts and produce the combined report",
    [
      "python main.py --data data/",
      " ",
      "This will:",
      "  - Download any missing RADET files from Azure automatically",
      "  - Process every available cohort month",
      "  - Save output/All_Cohorts_retention.xlsx on your computer",
      "  - Upload the file to Azure (art-cohort-retention-analysis container)",
    ],
    C.darkBlue
  ),
  blank(),
  infoBox(
    "Run ONE specific cohort only",
    [
      "python main.py --data data/ --cohort-start 2025-10",
      " ",
      "Replace 2025-10 with the year and month you want (e.g. 2026-01 for January 2026).",
      "The output file is saved locally only — it is not uploaded to Azure.",
    ],
    C.teal
  ),
  blank(),
  h2("What you will see on screen"),
  para("As the system runs it prints progress updates so you know what is happening:"),
  blank(),
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [new TableRow({ children: [new TableCell({
      width:{size:9360,type:WidthType.DXA}, borders:allBorders(C.midBlue,6),
      shading:{fill:"F0F4FA",type:ShadingType.CLEAR}, margins:{top:140,bottom:140,left:220,right:220},
      children:[
        ...([
          "  Cohort  Oct 2025",
          "  [1/4] Loading & validating RADETs ...",
          "        547 baseline records | 6,670 exceptions",
          "        2 period RADET(s) loaded",
          "  [2/4] Constructing cohorts ...",
          "        547 records in cohort window",
          "  [3/4] Classifying viral load ...",
          "  [4/4] Classifying outcomes ...",
          "         3m [period]: 547 due  ->  Retained: 518 | Died: 22 | TO: 5",
          "         6m [period]: 547 due  ->  Retained: 482 | Died: 28 | TO: 23",
          "        12m: no clients due yet",
          "  [5/6] Computing metrics ...",
          "  [6/6] Writing workbook ...",
          "     3m | n= 547 | Net retention = 95.6%",
          "     6m | n= 547 | Net retention = 92.6%",
          "  [Azure] Uploading  All_Cohorts_retention.xlsx",
          "  [Azure] Upload done",
        ]).map(line => new Paragraph({
          spacing:sp(0,20),
          children:[new TextRun({text:line,font:"Courier New",size:18,color:C.darkBlue})],
        })),
      ],
    })] }),],
  }),
  blank(),
  pageBreak(),
];

// =============================================================================
// SECTION 8 — Example: Oct 2025 cohort
// =============================================================================
const section8 = () => [
  h1("8. A Worked Example — October 2025 Cohort"),
  para("Here is exactly what the system does when you run it for the October 2025 cohort:"),
  blank(),

  // Timeline diagram
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [2200, 240, 2200, 240, 2220, 240, 2220],
    rows: [
      // Labels row
      new TableRow({ children: [
        new TableCell({ width:{size:2200,type:WidthType.DXA}, borders:noBorders(), shading:{fill:C.darkBlue,type:ShadingType.CLEAR}, margins:{top:100,bottom:100,left:120,right:120},
          verticalAlign:VerticalAlign.CENTER,
          children:[
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"BASELINE",font:"Arial",size:17,bold:true,color:C.white})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"Oct 2025",font:"Arial",size:22,bold:true,color:C.white})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"oct2025/",font:"Courier New",size:18,color:C.lightBlue})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"547 starters",font:"Arial",size:18,color:C.white})]}),
          ]}),
        new TableCell({ width:{size:240,type:WidthType.DXA}, borders:noBorders(), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:0,bottom:0,left:0,right:0},
          verticalAlign:VerticalAlign.CENTER,
          children:[new Paragraph({alignment:AlignmentType.CENTER, children:[new TextRun({text:"->",font:"Arial",size:20,bold:true,color:C.midGray})]})]}),
        new TableCell({ width:{size:2200,type:WidthType.DXA}, borders:noBorders(), shading:{fill:C.midBlue,type:ShadingType.CLEAR}, margins:{top:100,bottom:100,left:120,right:120},
          verticalAlign:VerticalAlign.CENTER,
          children:[
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"3 MONTHS",font:"Arial",size:17,bold:true,color:C.white})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"Jan 2026",font:"Arial",size:22,bold:true,color:C.white})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"jan2026/",font:"Courier New",size:18,color:C.lightBlue})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"518 retained",font:"Arial",size:18,color:C.white})]}),
          ]}),
        new TableCell({ width:{size:240,type:WidthType.DXA}, borders:noBorders(), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:0,bottom:0,left:0,right:0},
          verticalAlign:VerticalAlign.CENTER,
          children:[new Paragraph({alignment:AlignmentType.CENTER, children:[new TextRun({text:"->",font:"Arial",size:20,bold:true,color:C.midGray})]})]}),
        new TableCell({ width:{size:2220,type:WidthType.DXA}, borders:noBorders(), shading:{fill:C.teal,type:ShadingType.CLEAR}, margins:{top:100,bottom:100,left:120,right:120},
          verticalAlign:VerticalAlign.CENTER,
          children:[
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"6 MONTHS",font:"Arial",size:17,bold:true,color:C.white})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"Apr 2026",font:"Arial",size:22,bold:true,color:C.white})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"apr2026/",font:"Courier New",size:18,color:C.white})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"482 retained",font:"Arial",size:18,color:C.white})]}),
          ]}),
        new TableCell({ width:{size:240,type:WidthType.DXA}, borders:noBorders(), shading:{fill:C.white,type:ShadingType.CLEAR}, margins:{top:0,bottom:0,left:0,right:0},
          verticalAlign:VerticalAlign.CENTER,
          children:[new Paragraph({alignment:AlignmentType.CENTER, children:[new TextRun({text:"->",font:"Arial",size:20,bold:true,color:C.midGray})]})]}),
        new TableCell({ width:{size:2220,type:WidthType.DXA}, borders:noBorders(), shading:{fill:C.midGray,type:ShadingType.CLEAR}, margins:{top:100,bottom:100,left:120,right:120},
          verticalAlign:VerticalAlign.CENTER,
          children:[
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"12 MONTHS",font:"Arial",size:17,bold:true,color:C.white})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,20), children:[new TextRun({text:"Oct 2026",font:"Arial",size:22,bold:true,color:C.white})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"oct2026/",font:"Courier New",size:18,color:C.white})]}),
            new Paragraph({alignment:AlignmentType.CENTER, spacing:sp(0,0), children:[new TextRun({text:"Not yet available",font:"Arial",size:18,color:C.white})]}),
          ]}),
      ]}),
    ],
  }),
  blank(),
  simpleTable(
    ["Milestone", "Folder used", "Result"],
    [
      ["Baseline (Oct 2025)", "oct2025/", "547 patients started ART in Oct 2025 — these form the cohort"],
      ["3 months (Jan 2026)", "jan2026/", "518 still retained | 22 died | 5 transferred | 1 stopped"],
      ["6 months (Apr 2026)", "apr2026/", "482 still retained | 28 died | 23 transferred | 6 stopped"],
      ["12 months (Oct 2026)", "oct2026/  (empty)", "Not yet due — folder empty, no data downloaded from Azure"],
      ["24 months (Oct 2027)", "oct2027/  (empty)", "Not yet due — future date"],
    ],
    [2400, 2400, 4560]
  ),
  blank(),
  paraRuns([
    { text: "Net retention at 3 months: ", bold: true },
    { text: "95.6%   (518 retained out of 542 net denominator)" },
  ]),
  paraRuns([
    { text: "Net retention at 6 months: ", bold: true },
    { text: "92.6%   (482 retained out of 524 net denominator)" },
  ]),
  blank(),
  pageBreak(),
];

// =============================================================================
// SECTION 9 — Quick reference
// =============================================================================
const section9 = () => [
  h1("9. Quick Reference"),
  blank(),
  infoBox("Run all cohorts (most common)", ["python main.py --data data/"], C.darkBlue),
  blank(),
  infoBox("Run one cohort", ["python main.py --data data/ --cohort-start 2025-10"], C.teal),
  blank(),
  infoBox("Upload current output file to Azure manually", [
    "python -c \"",
    "from pathlib import Path; from dotenv import load_dotenv; load_dotenv()",
    "from engine.blob import upload_output",
    "upload_output(Path('output/All_Cohorts_retention.xlsx'))\"",
  ], C.purple),
  blank(),
  blank(),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    border: { top: { style: BorderStyle.SINGLE, size: 4, color: C.lightBlue, space: 4 } },
    spacing: sp(200, 0),
    children: [new TextRun({ text: "Achieving Health Nigeria Initiative (AHNi)  |  Strategic Information / MEL Unit  |  May 2026", font: "Arial", size: 18, color: C.gray })],
  }),
];

// =============================================================================
// BUILD DOCUMENT
// =============================================================================
const doc = new Document({
  numbering: {
    config: [
      { reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "-",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "bullets2",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "o",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1080, hanging: 360 } } } }] },
    ],
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: C.darkBlue },
        paragraph: { spacing: { before: 400, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: C.midBlue },
        paragraph: { spacing: { before: 280, after: 80 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: C.darkGray },
        paragraph: { spacing: { before: 200, after: 60 }, outlineLevel: 2 } },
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
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.lightBlue, space: 4 } },
          tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
          children: [
            new TextRun({ text: "ART Cohort Retention Engine", font: "Arial", size: 18, bold: true, color: C.darkBlue }),
            new TextRun({ text: "\tSimple Guide  |  AHNi  |  May 2026", font: "Arial", size: 18, color: C.gray }),
          ],
        })],
      }),
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          border: { top: { style: BorderStyle.SINGLE, size: 4, color: C.lightBlue, space: 4 } },
          tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
          children: [
            new TextRun({ text: "Achieving Health Nigeria Initiative (AHNi)", font: "Arial", size: 16, color: C.gray }),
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
    ],
  }],
});

const outPath = path.join(__dirname, "ART_Cohort_Engine_Guide.docx");
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outPath, buf);
  console.log("Done:", outPath);
}).catch(err => { console.error(err); process.exit(1); });
