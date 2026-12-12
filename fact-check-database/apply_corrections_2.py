#!/usr/bin/env python3
"""Round-2 corrections: mark discrepancy log #1/#4 SUPERSEDED (by #10/#15,
history retained) and add exact supplement .docx filename to every
Table S2/S3 citation cell that lacks it. No verified values changed.
Preprint: Ino et al., medRxiv 4 May 2026, DOI 10.64898/2026.05.02.26352243v1.
S1=supp_dc1.docx, S2=supp_dc2.docx, S3=supp_dc3.docx."""
import copy, math, pathlib
import openpyxl
from openpyxl.styles import Font, PatternFill

P = pathlib.Path.home() / ("workspace/goals/kobe-selection-assignment/files/"
    "kobe-ses-fact-check-database/kobe-ses-fact-check-database.xlsx")
wb = openpyxl.load_workbook(P)
ws, log = wb["Fact-check database"], wb["Discrepancy log"]

def sub(sheet, coord, old, new):
    c = sheet[coord]
    assert isinstance(c.value, str), (coord, c.value)
    if new in c.value: return
    assert old in c.value, (coord, c.value)
    c.value = c.value.replace(old, new, 1)

def height(sheet, r):
    widths = [sheet.column_dimensions[openpyxl.utils.get_column_letter(c)].width or 10
              for c in range(1, sheet.max_column + 1)]
    lines = 1
    for c, w in enumerate(widths, 1):
        v = sheet.cell(row=r, column=c).value
        if isinstance(v, str):
            lines = max(lines, math.ceil(len(v) / max(w - 1, 5)))
    sheet.row_dimensions[r].height = min(max(30, lines * 15), 180)

# 1. SUPERSEDED annotations (log #1 = sheet row 2, #4 = sheet row 5)
for row, by in ((2, 10), (5, 15)):
    assert log.cell(row=row, column=1).value == (1 if row == 2 else 4)
    b = log.cell(row=row, column=2)
    if not b.value.startswith("SUPERSEDED"):
        b.value = f"SUPERSEDED by #{by} \u2014 " + b.value
    b.font = Font(name="Calibri", size=10, bold=True, color="9C5700")
    b.fill = PatternFill("solid", fgColor="FFEB9C")
    e = log.cell(row=row, column=5)
    note = f" SUPERSEDED by #{by} \u2014 see that entry for current wording; retained for history."
    if "SUPERSEDED" not in e.value:
        e.value = e.value.rstrip().rstrip(".") + "." + note
    height(log, row)

# cross-reference to superseded #4 in fact-check sheet
sub(ws, "F42", "See Discrepancy log #4.",
    "See Discrepancy log #4 (superseded by #15).")

# 2. Exact supplement filename on every Table S2/S3 citation lacking it
edits = [
 (ws, "B30", "in Supplementary Table S2)",
  "in Supplementary Table S2, supp_dc2.docx)"),
 (ws, "D31", "Supplementary Table S2, PCL-5 total row",
  "Supplementary Table S2 (supp_dc2.docx), PCL-5 total row"),
 (ws, "F31", "is in Table S2.", "is in Table S2 (supp_dc2.docx)."),
 (ws, "D34", "correct ranges p.9 / Table S2)",
  "correct ranges p.9 / Table S2, supp_dc2.docx)"),
 (ws, "B38", "Supplementary Table S3 gives",
  "Supplementary Table S3 (supp_dc3.docx) gives"),
 (ws, "F48", "S2 values:", "S2 values (supp_dc2.docx):"),
 (log, "E3", "Supplementary Table S2 govern",
  "Supplementary Table S2 (supp_dc2.docx) govern"),
 (log, "F15", "Cite S2 for permutation/LOO detail and S3 for",
  "Cite S2 (supp_dc2.docx) for permutation/LOO detail and S3 (supp_dc3.docx) for"),
 # generic S1-S3 searched rows: name all three files
 (ws, "C18", "supplements S1\u2013S3 (searched)",
  "supplements S1\u2013S3 (supp_dc1.docx, supp_dc2.docx, supp_dc3.docx; searched)"),
 (ws, "C29", "supplements S1\u2013S3 (searched)",
  "supplements S1\u2013S3 (supp_dc1.docx, supp_dc2.docx, supp_dc3.docx; searched)"),
 (ws, "C34", "supplements S1\u2013S3 (searched)",
  "supplements S1\u2013S3 (supp_dc1.docx, supp_dc2.docx, supp_dc3.docx; searched)"),
 (log, "D8", "supplements S1\u2013S3;",
  "supplements S1\u2013S3 (supp_dc1.docx, supp_dc2.docx, supp_dc3.docx);"),
 (ws, "B29", "supplements S1\u2013S3:",
  "supplements S1\u2013S3 (supp_dc1.docx, supp_dc2.docx, supp_dc3.docx):"),
 (log, "D9", "not in text or S1\u2013S3",
  "not in text or S1\u2013S3 (supp_dc1.docx, supp_dc2.docx, supp_dc3.docx)"),
]
for sheet, coord, old, new in edits:
    sub(sheet, coord, old, new)
    height(sheet, sheet[coord].row)

wb.properties.title = "Kobe SES Fact Check Database"
wb.save(P)
print("saved", P)
