#!/usr/bin/env python3
"""Round-4 correction (12 Dec 2026): restore the memantine permutation
p = 0.10 detail, removed in the v10 round on the premise that it was
"unverified". That premise was wrong: the figure IS in the preprint
Discussion (p.13) — "formal hypothesis testing is mathematically
underpowered (minimum two-sided exact permutation p = 0.10) and is not
reported" — and the Table S3 notes state it twice (minimum over
C(6,3) = 20 splits is 0.10). It is the MINIMUM ATTAINABLE p-value under
the exact permutation setup, NOT an observed p-value and NOT evidence of
a memantine effect. Restored in the memantine fact-check row, log #30 is
marked SUPERSEDED by new log #31, and the About counts go 30 -> 31.
Fact-check rows stay at 47. No other verified value changes.
Preprint: Ino et al., medRxiv 4 May 2026, DOI 10.64898/2026.05.02.26352243v1.
S1=supp_dc1.docx, S2=supp_dc2.docx, S3=supp_dc3.docx."""
import copy, math, pathlib
import openpyxl

P = pathlib.Path.home() / ("workspace/goals/kobe-selection-assignment/files/"
    "kobe-ses-fact-check-database/kobe-ses-fact-check-database.xlsx")
wb = openpyxl.load_workbook(P)
ws, log = wb["Fact-check database"], wb["Discrepancy log"]
about = wb["About & how to use"]

assert ws.max_row == 48, ws.max_row          # header + 47 fact-check rows
assert log.max_row == 31, log.max_row        # header + 30 entries
assert log.cell(row=31, column=1).value == 30

# 1. Memantine fact-check row: restore the 0.10 minimum with its source.
for row in ws.iter_rows(min_row=2):
    if row[0].value == "Memantine co-medication (mechanistic confounder)":
        old = row[1].value
        assert "Formal testing by memantine status was underpowered and is not reported" in old, old
        row[1].value = ("Half the cohort on stable memantine therapy at enrolment: "
            "3 of 6 participants (H01, H08, H14), doses unchanged throughout. "
            "Memantine is an NMDA receptor antagonist and is flagged by the authors "
            "as a substantive mechanistic confounder. Formal hypothesis testing by "
            "memantine status was not reported because the analysis was mathematically "
            "underpowered; the minimum attainable two-sided exact permutation p-value "
            "was 0.10 (minimum over C(6,3) = 20 splits). No memantine-related effect "
            "was demonstrated; Supplementary Table S3 (supp_dc3.docx) gives "
            "per-participant outcomes descriptively")
        row[3].value = ("Discussion / Limitations p.13; Supplementary Table S3 "
            "(supp_dc3.docx) incl. its notes, which state the 0.10 minimum twice; "
            "Supplementary Table S1 (supp_dc1.docx)")
        row[5].value = ("Belongs in the report limitations. Descriptive per-participant "
            "sensitivity only \u2014 no inferential test by memantine status. Restored "
            "12 Dec 2026: the 0.10 minimum is in the preprint Discussion (p.13) and "
            "stated twice in the Table S3 notes (minimum over C(6,3) = 20 splits); "
            "it is the minimum attainable p-value, NOT an observed p-value or "
            "evidence of a memantine effect.")
        print("memantine fact row restored:", row[0].value)
        break
else:
    raise AssertionError("memantine fact row not found")

# 2. Log #30: mark SUPERSEDED by #31 (history retained, as with #1 and #4).
assert "Memantine permutation p=0.10 detail removed" in log.cell(row=31, column=2).value
log.cell(row=31, column=2).value = ("SUPERSEDED by #31 \u2014 Memantine permutation "
    "p=0.10 detail removed")
log.cell(row=31, column=4).value = (log.cell(row=31, column=4).value +
    "; SUPERSEDED by #31 \u2014 see that entry for the current wording; retained for history.")
log.cell(row=31, column=5).value = (log.cell(row=31, column=5).value +
    " SUPERSEDED by #31 (12 Dec 2026): the 0.10 figure IS in the preprint and has been restored.")
print("log #30 marked SUPERSEDED by #31")

# 3. New log #31: the restoration.
NEW = (31, "Memantine permutation p=0.10 detail restored",
  "\u201cMinimum two-sided exact permutation p=0.10\u201d removed in the v10 round as "
  "\u2018unverified\u2019 (log #30); formal testing described only as underpowered and not reported",
  "Minimum attainable two-sided exact permutation p-value was 0.10 \u2014 IS in the preprint "
  "Discussion (p.13) and stated twice in the Table S3 notes (minimum over C(6,3) = 20 splits); "
  "it is the minimum attainable p-value, not an observed p-value and not evidence of a "
  "memantine effect",
  "Preprint Discussion p.13 + Supplementary Table S3 notes (supp_dc3.docx) govern \u2014 restore "
  "in report, guide, manual and interview Q49, and in the memantine fact-check row",
  "\u201cFormal hypothesis testing by memantine status was not reported because the analysis "
  "was mathematically underpowered; the minimum attainable two-sided exact permutation "
  "p-value was 0.10.\u201d")
widths = [log.column_dimensions[openpyxl.utils.get_column_letter(c)].width or 10
          for c in range(1, log.max_column + 1)]
r = log.max_row + 1
log.append(list(NEW))
for ci, cell in enumerate(log[r], start=1):
    cell.font = openpyxl.styles.Font(name="Calibri", size=10)
    cell.alignment = openpyxl.styles.Alignment(vertical="top", wrap_text=True,
        horizontal="center" if ci == 1 else "left")
    cell.border = copy.copy(log.cell(row=r - 1, column=ci).border)
    if r % 2 == 0:
        cell.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E2F3")
lines = 1
for c, w in enumerate(widths, 1):
    v = log.cell(row=r, column=c).value
    if isinstance(v, str):
        lines = max(lines, math.ceil(len(v) / max(w - 1, 5)))
log.row_dimensions[r].height = min(max(30, lines * 15), 180)
print("added log #", NEW[0])

assert log.max_row == 32, log.max_row  # header + 31 entries

# 4. About counts: discrepancy entries now 31; fact rows unchanged (47).
for row in about.iter_rows(min_row=1):
    c = row[0]
    if isinstance(c.value, str) and c.value.startswith("Fact-check rows:"):
        assert "Discrepancy log entries: 30." in c.value, c.value
        c.value = c.value.replace("Discrepancy log entries: 30.",
                                  "Discrepancy log entries: 31.")
        print("About counts updated:", c.value)

wb.save(P)
print("saved", P, "| fact rows 47 | discrepancies 31")
