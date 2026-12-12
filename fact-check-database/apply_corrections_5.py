#!/usr/bin/env python3
"""Round-5 correction (12 Dec 2026): external reviewer's three small
corrections to the proposed experiments (not the core summary).
#32 "continuous distress monitoring" removed from the report Safety
paragraph (participants cannot continuously report subjective distress
while asleep). #33 "holding acoustic exposure constant" -> "holding the
delivery parameters constant" in Experiment 2 (report, guide, manual):
standardised delivery parameters do not make acoustic exposure identical,
since different selected sounds differ acoustically. #34 memantine
mechanism wording made more cautious (report, guide, manual, interview
Q49): NMDA signalling "is involved in" plasticity/memory processes
relevant to SES, rather than a mechanism "directly implicated". This is a
caution/style improvement, NOT a factual correction: the preprint's own
Discussion (p.13) says memantine is "an N-methyl-D-aspartate receptor
antagonist, a mechanism directly implicated in the synaptic plasticity,
memory reconsolidation, and fear-extinction processes that SES is designed
to engage" and calls it "a substantive mechanistic confounder" — that
preprint wording is kept, the p = 0.10 sentence is unchanged, and no
memantine effect is demonstrated. Fact-check rows stay at 47; log 31 -> 34.
Preprint: Ino et al., medRxiv 4 May 2026, DOI 10.64898/2026.05.02.26352243v1.
"""
import copy, math, pathlib
import openpyxl

P = pathlib.Path.home() / ("workspace/goals/kobe-selection-assignment/files/"
    "kobe-ses-fact-check-database/kobe-ses-fact-check-database.xlsx")
wb = openpyxl.load_workbook(P)
ws, log = wb["Fact-check database"], wb["Discrepancy log"]
about = wb["About & how to use"]

assert ws.max_row == 48, ws.max_row          # header + 47 fact-check rows
assert log.max_row == 32, log.max_row        # header + 31 entries
assert log.cell(row=32, column=1).value == 31

NEW = [
 (32, "\u201cContinuous distress monitoring\u201d removed (report Safety paragraph)",
  "\u201cBoth experiments therefore require \u2026 predefined distress limits, "
  "continuous distress monitoring, and immediate stopping criteria for adverse "
  "psychological reactions \u2026\u201d (report Safety paragraph)",
  "Participants cannot continuously report subjective distress while asleep; "
  "the report now requires monitoring of distress during waking assessments, "
  "overnight physiological and sleep monitoring, and immediate stopping criteria "
  "for signs of adverse psychological reactions",
  "Reviewer correction 12 Dec 2026 \u2014 participants are asleep during SES, so "
  "continuous subjective-distress reporting is impossible; waking-assessment "
  "monitoring + overnight physiological/sleep monitoring is the correct form. "
  "No number or finding changes",
  "\u201cBoth experiments therefore require clinician supervision during sound "
  "selection, informed consent with an explicit right to withdraw, predefined "
  "distress limits, monitoring of distress during waking assessments, overnight "
  "physiological and sleep monitoring, and immediate stopping criteria for signs "
  "of adverse psychological reactions, under ethics oversight.\u201d"),
 (33, "\u201cHolding acoustic exposure constant\u201d replaced (Experiment 2)",
  "\u201cholding acoustic exposure constant (30-second sequences, maximum 50 dB, "
  "same N3 timing and number of presentations)\u201d (report, guide, manual, "
  "Experiment 2)",
  "Standardising delivery parameters does not make acoustic exposure identical, "
  "since different selected sounds have different acoustic characteristics; "
  "only the delivery parameters are held constant",
  "Reviewer correction 12 Dec 2026 \u2014 delivery parameters (30-second "
  "sequences, same maximum volume, N3 timing, number of presentations) are "
  "what is standardised, not the acoustic exposure itself. No number changes",
  "\u201cholding the delivery parameters constant (30-second sequences, the same "
  "maximum volume, N3 timing, and number of presentations)\u201d"),
 (34, "Memantine mechanism wording made more cautious (report, guide, manual, interview Q49)",
  "\u201c\u2026 memantine is an NMDA receptor antagonist, a mechanism directly "
  "implicated in synaptic plasticity, memory reconsolidation and fear-extinction "
  "processes that SES is designed to engage \u2026\u201d (report, guide, manual, "
  "interview Q49)",
  "NMDA signalling is involved in synaptic plasticity and memory-related "
  "processes relevant to the intervention; memantine remains a potential "
  "mechanistic confounder and the preprint\u2019s own \u201csubstantive mechanistic "
  "confounder\u201d wording is kept. The p = 0.10 sentence is unchanged and no "
  "memantine-related effect was demonstrated",
  "Reviewer correction 12 Dec 2026 \u2014 caution/style improvement, NOT a factual "
  "correction: the preprint\u2019s own Discussion (p.13) says memantine is \u201can "
  "N-methyl-D-aspartate receptor antagonist, a mechanism directly implicated in "
  "the synaptic plasticity, memory reconsolidation, and fear-extinction "
  "processes that SES is designed to engage\u201d and calls it \u201ca substantive "
  "mechanistic confounder\u201d; that wording was faithful to the preprint. "
  "Preprint Discussion p.13 + Supplementary Table S3 (supp_dc3.docx) govern",
  "\u201cThe authors identify memantine as a potential mechanistic confounder "
  "because it is an NMDA receptor antagonist, and NMDA signalling is involved "
  "in synaptic plasticity and memory-related processes relevant to the "
  "intervention.\u201d Keep \u201csubstantive mechanistic confounder\u201d and the "
  "p = 0.10 sentence exactly as they stand."),
]
widths = [log.column_dimensions[openpyxl.utils.get_column_letter(c)].width or 10
          for c in range(1, log.max_column + 1)]
for entry in NEW:
    r = log.max_row + 1
    log.append(list(entry))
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
    print("added log #", entry[0])

assert log.max_row == 35, log.max_row  # header + 34 entries

for row in about.iter_rows(min_row=1):
    c = row[0]
    if isinstance(c.value, str) and c.value.startswith("Fact-check rows:"):
        assert "Discrepancy log entries: 31." in c.value, c.value
        c.value = c.value.replace("Discrepancy log entries: 31.",
                                  "Discrepancy log entries: 34.")
        print("About counts updated:", c.value)

wb.save(P)
print("saved", P, "| fact rows 47 | discrepancies 34")
