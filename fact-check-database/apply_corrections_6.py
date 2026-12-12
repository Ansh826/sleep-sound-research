#!/usr/bin/env python3
"""V13 spreadsheet corrections (12 Dec 2026):
Fix 1 — p=0.015 oddity framing restored: fact-check row updated,
        discrepancy-log #17 superseded by new #35 (with recomputation).
Fix 2 — 50 dB calibrated-volume correction: new discrepancy-log #36.
About-sheet counts updated (34 -> 36 log entries).
Canonical #35/#36 texts match the manual log entries verbatim
(xlsx "Correct version" column).
"""
import copy
import math

import openpyxl

PATH = "kobe-ses-fact-check-database.xlsx"  # run from this folder

LOG35 = open("/tmp/kobe_v13/log35.txt", encoding="utf-8").read()
LOG36 = open("/tmp/kobe_v13/log36.txt", encoding="utf-8").read()
RECOMP = ("My recomputation from the reported summary statistics: "
          "between-version Welch \u22480.014 (matches); within-B one-sample t "
          "\u22480.025 two-sided (\u22480.013 one-sided), which does not match "
          "0.015. The authors may have used raw data. Flag the oddity if "
          "asked; do not guess a reason.")

wb = openpyxl.load_workbook(PATH)

# --- Fix 1: fact-check row ---------------------------------------------
ws = wb["Fact-check database"]
target = None
for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    if row[0].value and "within-Version-B (second" in str(row[0].value):
        target = row[0].row
        break
assert target, "fact-check row not found"
ws.cell(row=target, column=2).value = (
    "Within-Version-B mean change \u22125.0 (SD 2.4) also reported with "
    "nominal p=0.015, labelled Welch t-test; the preprint does not explain "
    "how this within-version value was obtained. Two SEPARATE comparisons "
    "share p=0.015; both exploratory")
ws.cell(row=target, column=6).value = (
    "Both exploratory. The preprint labels the within-Version-B p Welch "
    "and does not explain how it arises. " + RECOMP)
print(f"fact-check row {target} updated")

# --- Discrepancy log: supersede #17, append #35/#36 ---------------------
ws = wb["Discrepancy log"]
assert ws.max_row == 35, f"expected 35 rows (header+34), got {ws.max_row}"
assert ws.cell(row=18, column=1).value == 17
b17 = ws.cell(row=18, column=2)
b17.value = "SUPERSEDED by #35 \u2014 " + b17.value
e17 = ws.cell(row=18, column=5)
e17.value = (e17.value +
             " SUPERSEDED by #35 \u2014 see that entry for current wording.")
print("log #17 marked SUPERSEDED by #35")

new_rows = [
    [35,
     "p=0.015 oddity framing restored; #17 superseded (report, guide, "
     "manual, interview Q24)",
     "\u201cBoth are exploratory; two separate comparisons can each round "
     "to p = 0.015\u201d / \u201cthat on its own is not a mistake\u201d "
     "(report Finding 3, guide, manual, interview Q24) \u2014 log #17 "
     "framing",
     LOG35,
     "Preprint p.9 + recomputation from reported summary statistics "
     "govern \u2014 within-B p labelled Welch but unexplained; flag the "
     "oddity, do not guess a reason. Supersedes #17",
     "Report: \u201cBoth are exploratory, and the preprint does not "
     "explain how the within-version value was obtained (a one-sample "
     "t-test on the reported mean, SD and n=4 gives p\u22480.025 by my "
     "own calculation).\u201d Guide/manual/Q24: \u201cThe preprint labels "
     "the within-Version-B p Welch and does not explain how it arises. "
     + RECOMP + "\u201d"],
    [36,
     "50 dB wording corrected: candidate cap vs individually calibrated "
     "delivered volume (guide, manual, interview)",
     "Delivered sound described as \u201cno louder than 50 dB\u201d / "
     "\u201cmaximum 50 dB (about a quiet conversation)\u201d / \u201cnot "
     "the acoustic ceiling (30 s, max 50 dB in both)\u201d (guide, "
     "manual, interview incl. Q39 \u201cacoustic exposure held constant "
     "(30-second sequences, maximum 50 dB, \u2026)\u201d)",
     LOG36,
     "Preprint Methods govern \u2014 candidate sounds \u226430 s and "
     "\u226450 dB; overnight volume individually calibrated (ceiling = "
     "100%, ramped 20%\u2192100% over 80 s); no other protocol aspect "
     "differed between Version A and B",
     "\u201cCandidate sounds were \u226430 s and \u226450 dB; at night, "
     "stimulus volume was individually calibrated (participant-specific "
     "ceiling = 100%, ramped from 20% to 100% over 80 s). No other "
     "protocol aspect differed between Version A and B.\u201d Remove "
     "\u201cabout a quiet conversation\u201d."],
]
widths = [6.0, 42.0, 48.0, 58.0, 48.0, 52.0]
for values in new_rows:
    r = ws.max_row + 1
    for c, value in enumerate(values, start=1):
        cell = ws.cell(row=r, column=c, value=value)
        src = ws.cell(row=35, column=c)  # style template: entry #34
        cell.font = copy.copy(src.font)
        cell.fill = copy.copy(src.fill)
        cell.alignment = copy.copy(src.alignment)
        cell.border = copy.copy(src.border)
    lines = max(math.ceil(len(str(v)) / (widths[i] * 1.02))
                for i, v in enumerate(values))
    ws.row_dimensions[r].height = max(60.0, lines * 12.9)
    print(f"log #{values[0]} appended at row {r} (height "
          f"{ws.row_dimensions[r].height:.0f})")

# --- About counts --------------------------------------------------------
ws = wb["About & how to use"]
a6 = ws["A6"]
assert "Discrepancy log entries: 34." in a6.value
a6.value = a6.value.replace("Discrepancy log entries: 34.",
                            "Discrepancy log entries: 36.")
print("About counts updated:", a6.value)

wb.save(PATH)
print("saved", PATH)
