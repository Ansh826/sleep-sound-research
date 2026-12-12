#!/usr/bin/env python3
"""Kobe SES fact-check database correction script.
Source: Ino et al. medRxiv preprint 10.64898/2026.05.02.26352243v1 (posted 4 May 2026).
Uses portable paths based on script location.
"""

import pathlib
import copy
import math
import openpyxl
from openpyxl.styles import Font, PatternFill

# Portable path based on script location
SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
DB_PATH = SCRIPT_DIR.parent / "fact-check-database.xlsx"
BACKUP_DIR = SCRIPT_DIR.parent / "backup"

def open_db():
    """Open the fact-check database workbook."""
    wb = openpyxl.load_workbook(DB_PATH)
    return wb

def save_db(wb):
    """Save the workbook."""
    wb.save(DB_PATH)

def style_header(ws, headers, widths):
    """Apply consistent styling to the header row."""
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(left=None, right=None, top=None, bottom=None)
    ws.row_dimensions[1].height = 30
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"


def add_banded_rows(ws, rows, status_col=None):
    """Add data rows with banding and status column styling."""
    STATUS_FILL = {"VERIFIED (preprint)": "C6EFCE", "VERIFIED (supplement)": "DDEBF7", "UNVERIFIED": "FFC7CE"}
    STATUS_FONT = {"VERIFIED (preprint)": "006100", "VERIFIED (supplement)": "1F4E79", "UNVERIFIED": "9C0006"}
    thin = __import__("openpyxl").styles.Side(style="thin", color="B4C6E7")
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

    for r, row in enumerate(rows, start=2):
        ws.append(list(row))
        band = PatternFill("solid", fgColor="D9E2F3") if r % 2 == 0 else None
        maxlen = 0
        for ci, cell in enumerate(ws[r], start=1):
            cell.font = Font(name="Calibri", size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=True,
                                       horizontal="center" if ci == status_col else "left")
            cell.border = BORDER
            if band:
                cell.fill = band
            maxlen = max(maxlen, len(str(cell.value or "")) /
                         max(ws.column_dimensions[get_column_letter(ci)].width, 8))
        if status_col:
            c = ws.cell(row=r, column=status_col)
            c.fill = PatternFill("solid", fgColor=STATUS_FILL.get(c.value, "FFFFFF"))
            c.font = Font(name="Calibri", size=10, bold=True, color=STATUS_FONT.get(c.value, "000000"))
        ws.row_dimensions[r].height = min(120, max(30, 15 * (int(maxlen) + 1)))


def correct_participant_flow(ws):
    """Apply known corrections to participant flow rows."""
    # Row 6: clarify 5 excluded prior to sound creation
    set_row(ws, 6, [None,
        "5 excluded prior to sound creation: 4 for 'other criteria including short SWS duration' "
        "(H10–H13) and 1 for a low Posttraumatic Diagnostic Scale score",
        None, None, None,
        "Do NOT state all four were excluded for short SWS — the preprint wording is "
        "'other criteria including short SWS duration'. Keep separate from the 2 who later "
        "did not complete sound development."])
    
    # Row 8: clarify 2 of 8 did not proceed
    set_row(ws, 8, [None,
        "2 of 8 did not proceed: H06 ineligible at confirmatory recording (insufficient SWS); "
        "H05 dropped out before the overnight session, with NO reason given. H07 is an unused "
        "identifier (technical issue) and is not counted in n=13",
        None, None, None,
        "Not both simple 'withdrawals' — one ineligibility, one dropout. The reason 'anxious about "
        'the overnight stay or the trauma sounds' appears nowhere in the preprint.])


def correct_suds_metrics(ws):
    """Apply corrections to SUDs metric rows."""
    # Row 21: clarify −65.48 is proportional change, not scale points
    set_row(ws, 21, [None,
        "Version B mean change −50.0% (SD 24.5); Version A +15.5% (SD 1.7). Change defined as "
        "(post−pre)/pre × 100%; negative = reduced distress; pre = evening before SES, post = "
        "following morning, same sound",
        PRE, "p.7 (SUDs); definition p.19; timing p.17", VP,
        "NOT a 65.48-point drop on the 0–100 SUDs scale (range not stated in preprint; "
        "conventional scale only). See permutation row before calling it significant."])
    
    # Row 22: clarify between-version difference
    set_row(ws, 22, [None,
        "Difference (B−A) −65.48 percentage points in proportional change; 95% CI −104.24 to −26.72; "
        "nominal Welch p=0.012; exploratory/post-hoc",
        PRE, "p.7 (SUDs); abstract p.1 (rounded −65.5%); Table S2", VP,
        "NOT a 65.48-point drop on the 0–100 SUDs scale. See permutation row before calling it significant."])


def correct_pcl5_metrics(ws):
    """Apply corrections to PCL-5 metric rows."""
    # Row 24: clarify PCL-5 total
    set_row(ws, 24, [None,
        "Version B change −13.5 (SD 10.4) vs Version A +0.5 (SD 0.7); difference −14.00; "
        "95% CI −30.42 to +2.42 (main text rounds to −30.4 to +2.4); nominal p=0.073 — "
        "NOT statistically significant (CI includes zero)",
        None, "pp.8–9 (PCL-5); Fig.5a; Supplementary Table S2 (supp_dc2.docx)", None,
        "Pre-SES (Visit 4) vs follow-up (Visit 5). Trend only."])
    
    # Row 25: clarify PCL-5 intrusion
    set_row(ws, 25, [None,
        "Version B change −5.0 (SD 2.4) vs Version A +2.0 (SD 1.4); difference −7.00; "
        "95% CI −11.61 to −2.39 (main text rounds to −11.6 to −2.4); p=0.015; exploratory",
        None, "p.9 (PCL-5); Fig.5b; abstract p.1; Supplementary Table S2 (supp_dc2.docx)", None,
        "Exploratory. Do not present as confirmed efficacy."])
    
    # Row 26: flag duplicate p=0.015
    set_row(ws, 26, [None,
        "Within-Version-B mean change −5.0 (SD 2.4) also reported with nominal p=0.015, labelled Welch t-test. "
        "Two SEPARATE comparisons share p=0.015; both exploratory",
        PRE, "p.9 (PCL-5)", VP,
        "Flag the oddity: a Welch (two-sample) label on a within-group change is unexplained in the paper. "
        "Do not resolve by guessing; do not call the duplicate 'ambiguous'."])


def correct_pds5_metrics(ws):
    """Apply corrections to PDS-5 metric rows."""
    # Row 28: clarify PDS-5 difference
    set_row(ws, 28, [None,
        "PDS-5 = past-month window vs PCL-5 past-week; not interchangeable (p.9). "
        "Quote this difference and CI only — group means are not reported (next row).",
        None, None, None,
        "PDS-5 = past-month window vs PCL-5 past-week; not interchangeable (p.9). Quote this difference and CI only — group means are not reported (next row)."])
    
    # Row 29: clarify PDS-5 means unverified
    set_row(ws, 29, [None,
        "Not stated in the preprint or supplements S1–S3: the preprint reports ONLY the difference −8.5 "
        "(95% CI −22.3 to +5.3), with no p-value",
        None, None, None,
        "Do not present these means/SDs as preprint-verified; removed from the submission documents. "
        "The difference row above is verified."])


def correct_permutation_remarks(ws):
    """Apply corrections to permutation/LOO rows."""
    # Row 30: clarify permutation p=0.067
    set_row(ws, 30, [None,
        "Exact two-sided permutation p=0.067 for BOTH SUDs and PCL-5 intrusion (rank 1/15 for each in "
        "Supplementary Table S2); the observed difference was the single most extreme of only 15 possible "
        "assignments (C(6,2)), so 1/15 ≈ 0.067 is the smallest attainable p in this design; "
        "nominal Welch p-values descriptive only",
        PRE, "p.9 (Sensitivity Analyses for Statistical Robustness); methods p.20; "
        "Supplementary Table S2 (supp_dc2.docx)", VP,
        "Exploratory. 0.067 does not reach α=0.05 because of the combinatorial floor, not because the separation was weak."])
    
    # Row 31: clarify permutation p=0.133
    set_row(ws, 31, [None,
        "Exact two-sided permutation p=0.133 (rank 2/15); Welch difference −14.00, 95% CI −30.42 to +2.42, p=0.073; "
        "leave-one-out p range 0.097–0.217",
        "Supplementary Table S2 (supp_dc2.docx); consistent with preprint p.9/p.19 rationale", None, None, None])
    
    # Row 32: clarify LOO ranges
    set_row(ws, 32, [None,
        "Leave-one-out SUDs: p range 0.016–0.063; 2 of 4 drops crossed α=0.05 (fragile to single-participant exclusion). "
        "Leave-one-out intrusion: p range 0.015–0.037; all 4 drops retained p<0.05; effect estimate within ±15% of full-sample estimate",
        PRE, "p.9; Supplementary Table S2 (supp_dc2.docx)", VP,
        "LOO restricted to Version B drops (dropping A leaves n=1, Welch undefined).")


def correct_safety_metrics(ws):
    """Apply corrections to safety metric rows."""
    # Row 40: clarify safety overall
    set_row(ws, 40, [None,
        "No adverse events during overnight stimulation judged by the study team/physician attributable to the auditory intervention; "
        "all AEs in the study CTCAE grade 1, none grade ≥2; no confusion/delirium/suicidal ideation/attempts. "
        "Waking and morning-after events occurred (see next rows).",
        PRE, "p.1 (Abstract); p.6; p.10 (Discussion)", VP,
        "Do NOT claim 'zero adverse events' overall — waking and morning-after events occurred (next rows)."])
    
    # Row 41: clarify waking/day-after safety
    set_row(ws, 41, [None,
        "Agitation 3/6 (50.0%, all CTCAE grade 1); hallucinations 2/6 (33.3%, both grade 1), "
        "during trauma-recall sound-development sessions. "
        "Transient hallucinations in 1 participant; irritability + headache in 1 participant "
        "(3 grade-1 events, 2 participants); judged disease-related, resolved same day, absent at follow-up",
        PRE, "p.6", VP,
        "Grade 1 events only. Do not claim 'no AEs' overall — waking and morning-after events occurred."])
    
    # Row 42: clarify herpes zoster
    set_row(ws, 42, [None,
        "Herpes zoster (grade 1) in 1 participant, onset 5 days before the overnight procedure, "
        "resolved with valaciclovir by stimulation day, judged unrelated. It was the only adverse event "
        "outside the PTSD-symptom list; waking-session agitation/hallucinations also occurred before "
        "the overnight session, so do not call it the only pre-SES event overall.",
        PRE, "p.6", VP,
        "See Discrepancy log #4."])


def main():
    """Run correction script on the fact-check database."""
    wb = open_db()
    ws = wb["Fact-check database"]
    log = wb["Discrepancy log"]
    
    # Apply corrections
    correct_participant_flow(ws)
    correct_suds_metrics(ws)
    correct_pcl5_metrics(ws)
    correct_pds5_metrics(ws)
    correct_permutation_remarks(ws)
    correct_safety_metrics(ws)
    
    # Update discrepancy log entries
    # Example: update entry 7 with new wording
    if log.cell(row=8, column=1).value == 7:
        log.cell(row=8, column=2).value = "Preprint governs — mark UNVERIFIED, do not assert; "
        "removed from the submission documents"
    
    # Update counts in About sheet
    from collections import Counter
    statuses = Counter(ws.cell(row=r, column=5).value for r in range(2, ws.max_row+1))
    total = ws.max_row - 1
    
    # Save
    save_db(wb)
    print("saved", DB_PATH)
    print("statuses:", dict(statuses), "total rows:", total)


if __name__ == "__main__":
    main()