#!/usr/bin/env python3
"""Kobe SES fact-check database builder.
Source: Ino et al. medRxiv preprint 10.64898/2026.05.02.26352243v1 (posted 4 May 2026),
local 38-page PDF + supplementary Tables S1-S3 (.docx). Page refs = PDF page numbers.
"""

import pathlib
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Use portable path based on script location, not hardcoded user path
SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
OUT = str(SCRIPT_DIR.parent / "fact-check-database.xlsx")

PRE = "Ino et al., medRxiv preprint (4 May 2026)"
SUP = "Supplementary Table S2 (supp_dc2.docx)"
VP, VS, UN = "VERIFIED (preprint)", "VERIFIED (supplement)", "UNVERIFIED"

# Claim | Verified value | Source | Page/table/figure | Status | Notes
ROWS = [
    ("Bibliographic identity of assigned paper",
     "Ino K et al. Sound Exposure During Sleep (SES) in PTSD Patients: An Open-Label Feasibility Study. "
     "medRxiv [Preprint], posted 4 May 2026; DOI 10.64898/2026.05.02.26352243v1; trial jRCT1030230706",
     PRE, "p.1 (title page, abstract); registration also p.15, p.24", VP,
     "Primary source for the assignment per Prof. Sakaguchi. Preprint = not peer-reviewed; "
     "do not silently substitute any later journal version."),
    ("Study design",
     "Single-arm, open-label, uncontrolled feasibility trial; primary endpoint procedural feasibility; "
     "symptom outcomes secondary/exploratory, not powered for efficacy",
     PRE, "p.3 (Introduction); p.4 (Results); p.15 (Methods, Participants); p.18 (Outcomes)", VP,
     "No sham/placebo arm, no randomisation, no blinding (see blinding row). Feasibility ≠ proof of efficacy."),
    ("Blinding",
     "None: sleep technicians, post-hoc scorers and clinical outcome assessors were all unblinded "
     "to version/timing; no inter-rater reliability assessed",
     PRE, "p.19 (Methods, Blinding and Bias Control)", VP,
     "Expectancy/attention effects cannot be separated from any symptom change."),
    ("Participant flow — consent",
     "13 patients provided written informed consent (Sep 2024–Jun 2025)",
     PRE, "p.4 (Participant Flow); Fig.2 caption p.25; flow diagram p.29", VP, ""),
    ("Participant flow — excluded before sound development",
     "5 excluded prior to sound creation: 4 short slow-wave sleep (SWS), 1 low Posttraumatic Diagnostic Scale score",
     PRE, "p.4; Fig.2 caption p.25; p.29 (low PDS-5 n=1)", VP,
     "Keep separate from the 2 who later did not complete sound development."),
    ("Participant flow — entered sound development",
     "8 entered the sound-development phase with candidate stimuli prepared",
     PRE, "p.4; p.18 (Outcomes, feasibility funnel)", VP, ""),
    ("Participant flow — did not complete sound development",
     "2 of 8 did not proceed: H06 ineligible at confirmatory recording (insufficient SWS); "
     "H05 dropped out before overnight stimulation",
     PRE, "p.4; detail p.17 (Sound Selection)", VP,
     "Not both simple 'withdrawals' — one ineligibility, one dropout."),
    ("Participant flow — completed overnight SES + follow-up",
     "6 completed overnight SES (Visit 4; 6/6 of those entering Visit 4, 6/8 of sound-development entrants); "
     "all 6 attended follow-up (Visit 5)",
     PRE, "p.4; p.5 (Primary Outcome); p.18 (Outcomes)", VP, ""),
    ("Overnight cohort — sex and age",
     "All 6 women (100% female); mean age 40.5 years (SD 8.3), range 29–50",
     PRE, "p.1 (Abstract); Table 1 pp.4–5; p.5 text; p.13 (Limitations)", VP,
     "Do not generalise to men."),
    ("Recruitment / setting",
     "Referred via multiple psychiatric providers in Japan (incl. NCNP, Hori Mental Clinic); "
     "overnight SES at one site: Phase 1 Unit, Clinical Research Promotion Center, University of Tokyo Hospital; "
     "follow-up at participants' regular facilities",
     PRE, "p.15 (Participants); p.17 (Sleep Stimulation); p.18 (Follow-Up)", VP,
     "'Single-centre' is accurate for the overnight procedure only; recruitment was multi-provider. "
     "The preprint does not state participants' nationality — do not assert a 'Japanese sample' as a verified demographic."),
    ("Version A definition",
     "n=2 (H01, H02); final sound selected for overnight delivery constrained to SUDs 30–40 "
     "(candidates outside this range were still encountered during development)",
     PRE, "p.1 (Abstract); p.7 (SUDs); pp.15–16 (Screening and Stimulus Development)", VP, ""),
    ("Version B definition",
     "n=4 (H03, H08, H09, H14); physician-guided multi-criteria selection (IRB-approved Go/No-Go instrument), "
     "no fixed SUDs ceiling on the selected sound",
     PRE, "p.1 (Abstract); p.7 (SUDs); p.16", VP,
     "Version B ≠ simply louder sounds: duration cap and volume rules unchanged (see sound parameters)."),
    ("Version allocation — sequential, confounded",
     "NOT randomised: Version A enrolled Sep–Oct 2024, Version B Mar–Jun 2025 (procedures to Aug 2025); "
     "version vs enrolment month Pearson r=0.96, near-perfect collinearity",
     PRE, "p.9 (Sensitivity Analyses); p.13 (Limitations); p.20 (Methods); Fig.S6 p.38", VP,
     "Version, time, participant mix, staff experience and the amendment itself cannot be separated. "
     "Label effects 'protocol-version-associated exploratory signal'."),
    ("Stimulus-selection instrument disclosure",
     "Version B instrument held under sponsor confidentiality pending international patent application "
     "(domestic filing 2026-027927, 24 Feb 2026); structural details not disclosed publicly; "
     "available to qualified researchers/reviewers under NDA on request",
     PRE, "p.16; competing interests p.24", VP,
     "Limits independent reproducibility of Version B selection."),
]

ROWS += [
    ("Sound parameters",
     "Candidate/finalised sounds ≤30-second sequences, ≤50 dB; finalised stimulus a 30-second sequence, "
     "identical duration across participants and versions; overnight volume individually calibrated "
     "(lowest clearly audible level = 100% ceiling), ramped 20%→100% over 80 s",
     PRE, "p.15 (candidates); pp.16–17 (finalised); p.6–7 (stimulus/volume); p.17 (ramp)", VP, ""),
    ("Overnight delivery dose",
     "30-second sequence repeatedly delivered during SWS up to a cumulative cap of 600 seconds (10 minutes) per night; "
     "playback only after 90 s sustained SWS (3 consecutive N3 epochs, ≥90% N3 each); pause on leaving N3, full stop on wakefulness",
     PRE, "p.7; p.17 (Sleep Stimulation, Visit 4)", VP,
     "This is the verified dose description. See UNVERIFIED row below for '10 sounds × 60 s' phrasing."),
    ("Overnight session timing details (lights-out 22:00–23:00; 10 sounds × 60 s; first hour of N3 targeted)",
     "Not stated in the preprint text or supplements supplied",
     PRE + " + supplements S1–S3 (searched)", "— (no page/table/figure found)", UN,
     "Do not assert in the report. Verified alternative: 30-s sequence repeated to 600-s cumulative cap, "
     "gated on sustained N3 (p.7, p.17). If these details came from another source, cite that source separately."),
    ("Who controlled sound delivery",
     "Operated MANUALLY by the on-site sleep technician, who monitored sleep stage continuously and issued "
     "every start/pause/stop decision; parallel AI sleep classifier was for technical validation only and did NOT control delivery",
     PRE, "p.17 (Sleep Stimulation, Visit 4)", VP,
     "Never describe the tested intervention as autonomous/AI-controlled or closed-loop AI."),
    ("N3 targeting — proportion of stimulation in N3",
     "Mean 68.2% = 2,462/3,610 SECONDS of stimulation delivered during N3; individual range 31.2% (H14) to 88.5% (H09)",
     PRE, "p.6 (Protocol Fidelity and N3 Targeting); Table 2 p.7", VP,
     "Unit is seconds of stimulation, NOT epochs and NOT classifier accuracy. "
     "Low H14 value possibly spindle contamination hindering staging (p.6)."),
    ("N3 preservation — p=0.95 comparison",
     "Total N3 time did not differ significantly between home screening nights and the SES procedure night in the P1 unit: "
     "p=0.95, paired t-test (two-tailed)",
     PRE, "p.7; Figure 3h (caption p.25)", VP,
     "This is home-screening vs SES-night, NOT Version A vs B. Sleep latency/efficiency/arousal index/WASO/REM also non-significant; "
     "TST, N1, N2 were greater in P1 unit (p=0.045/0.028/0.007)."),
    ("SUDs — within-version change",
     "Version B mean change −50.0% (SD 24.5); Version A +15.5% (SD 1.7). Change defined as (post−pre)/pre × 100%; "
     "negative = reduced distress; pre = evening before SES, post = following morning, same sound",
     PRE, "p.7 (SUDs); definition p.19; timing p.17", VP, ""),
    ("SUDs — between-version difference",
     "Difference (B−A) −65.48 percentage points in proportional change; 95% CI −104.24 to −26.72; "
     "nominal Welch p=0.012; exploratory/post-hoc",
     PRE, "p.7 (SUDs); abstract p.1 (rounded −65.5%); Table S2", VP,
     "NOT a 65.48-point drop on the 0–100 SUDs scale. See permutation row before calling it significant."),
    ("PCL-5 total",
     "Version B change −13.5 (SD 10.4) vs Version A +0.5 (SD 0.7); difference −14.0; "
     "95% CI −30.4 to +2.4; nominal Welch p=0.073 — NOT statistically significant (CI includes zero)",
     PRE, "pp.8–9 (PCL-5); Fig.5a", VP,
     "Pre-SES (Visit 4) vs follow-up (Visit 5). Trend only."),
    ("PCL-5 intrusion — between-version",
     "Version B change −5.0 (SD 2.4) vs Version A +2.0 (SD 1.4); difference −7.0; "
     "95% CI −11.6 to −2.4; p=0.015; exploratory",
     PRE, "p.9 (PCL-5); Fig.5b; abstract p.1", VP, ""),
    ("PCL-5 intrusion — within-Version-B (second p=0.015)",
     "Within-Version-B mean change −5.0 (SD 2.4) also reported with nominal p=0.015, labelled Welch t-test. "
     "Two SEPARATE comparisons share p=0.015; both exploratory",
     PRE, "p.9 (PCL-5)", VP,
     "Flag the oddity: a Welch (two-sample) label on a within-group change is unexplained in the paper. "
     "Do not resolve by guessing; do not call the duplicate 'ambiguous'."),
    ("PCL-5 avoidance",
     "No avoidance numbers in the main PDF. Only: 'Avoidance, Negative Alterations in Cognition and Mood, and Hyperarousal subscales "
     "showed similar trends toward reduction in Version B, although not statistically significant (Figure 5c–e)'. Figure 5c is graphical only.",
     PRE, "p.9 (PCL-5); Fig.5c", VP,
     "Never quote an avoidance effect size. Negative alterations and hyperarousal also non-significant (p>0.05, p.9)."),
    ("PDS-5 total — between-version difference",
     "Mean difference −8.5 points; 95% CI −22.3 to +5.3; did not reach significance; no p-value given in main text",
     PRE, "p.9; Figure S4 (p.36)", VP,
     "PDS-5 = past-month window vs PCL-5 past-week; not interchangeable (p.9)."),
    ("PDS-5 group means (B −9.0 SD 6.2 vs A −0.5 SD 0.7)",
     "Not stated in the main preprint text or supplements S1–S3 supplied (only the −8.5 difference and CI are)",
     PRE + " + supplements S1–S3 (searched)", "— (no page/table/figure found)", UN,
     "Do not present these means/SDs as preprint-verified unless located in source data/figure values. "
     "The difference row above is verified."),
    ("Permutation sensitivity — SUDs & intrusion",
     "Exact two-sided permutation p=0.067 for BOTH SUDs and PCL-5 intrusion; observed difference was the single most extreme "
     "of only 15 possible assignments (C(6,2)), so 1/15 ≈ 0.067 is the smallest attainable two-sided p in this design; "
     "nominal Welch p-values descriptive only",
     PRE, "p.9 (Sensitivity Analyses for Statistical Robustness); methods p.20", VP,
     "Exploratory. 0.067 does not reach α=0.05 because of the combinatorial floor, not because the separation was weak."),
    ("Permutation — PCL-5 total",
     "Exact two-sided permutation p=0.133 (rank 2/15); consistent with preprint p.9/p.19 rationale",
     SUP + "; consistent with preprint p.9/p.19 rationale", "Supplementary Table S2, PCL-5 total row", VS,
     "Main text p.19 gives 2/15 ≈ 0.133 as the minimum attainable two-sided rank-test p; the outcome-specific 0.133 is in Table S2."),
    ("Leave-one-out — SUDs",
     "Dropping each Version B participant in turn: p range 0.016–0.063; 2 of 4 crossed α=0.05 (fragile to single-participant exclusion)",
     PRE, "p.9; Supplementary Table S2", VP,
     "LOO restricted to Version B drops (dropping A leaves n=1, Welch undefined)."),
    ("Leave-one-out — PCL-5 intrusion",
     "p range 0.015–0.037; all 4 drops retained p<0.05; effect estimate within ±15% of full-sample estimate",
     PRE, "p.9; Supplementary Table S2", VP, ""),
    ("Wrong LOO ranges to never use",
     "0.006–0.077 (SUDs) and 0.004–0.043 (intrusion) appear NOWHERE in the preprint or supplements",
     PRE + " + supplements S1–S3 (searched)", "— (absent; correct ranges p.9 / Table S2)", VP,
     "Correct ranges: SUDs 0.016–0.063; intrusion 0.015–0.037. See Discrepancy log #2."),
    ("Multiplicity / inference status",
     "No multiplicity correction across exploratory outcomes; all p-values nominal and exploratory; "
     "CIs/p-values are signal-strength measures for designing a future RCT, not confirmatory efficacy evidence",
     PRE, "p.20 (Statistical Analysis); p.15", VP, ""),
    ("Follow-up timing",
     "Follow-up assessment 1–4 weeks post-intervention (Visit 5); all 6 attended",
     PRE, "p.4; p.18 (Follow-Up)", VP,
     "Nothing known about durability beyond 4 weeks."),
    ("Depression / sleep quality / disability",
     "No worsening pre-intervention to follow-up: BDI-II mean change +0.83 (95% CI −5.72 to 7.38, p=0.757); "
     "PSQI −1.17 (−8.11 to 5.78, p=0.684); Sheehan Disability Scale domains all non-significant (p=0.289/0.140/0.741)",
     PRE, "p.6 (Safety and Adverse Events)", VP,
     "Wording is 'no worsening / no significant change', not proof of exact zero change."),
    ("Memantine co-medication",
     "Half the cohort on stable memantine: 3 of 6 (H01, H08, H14), doses unchanged throughout; flagged as substantive mechanistic confounder (NMDA antagonist)",
     PRE, "p.13 (Limitations); Supplementary Tables S1, S3", VP,
     "Descriptive sensitivity by memantine status in Table S3; no inferential test (underpowered)."),
    ("Safety — overnight stimulation",
     "No adverse events during overnight stimulation judged by the study team/physician attributable to the auditory intervention; "
     "all AEs in the study CTCAE grade 1, none grade ≥2; no confusion/delirium/suicidal ideation/attempts",
     PRE, "p.1 (Abstract); p.6; p.10 (Discussion)", VP,
     "Do NOT claim 'zero adverse events' overall — waking and morning-after events occurred (next rows)."),
    ("Safety — waking sound development",
     "Agitation 3/6 (50.0%, all CTCAE grade 1); hallucinations 2/6 (33.3%, both grade 1), "
     "during trauma-recall sound-development sessions",
     PRE, "p.6", VP, ""),
    ("Safety — morning after SES",
     "Transient hallucinations in 1 participant; irritability + headache in 1 participant (3 grade-1 events, 2 participants); "
     "judged disease-related, resolved same day, absent at follow-up",
     PRE, "p.6", VP, ""),
    ("Safety — pre-SES-onset event",
     "Only pre-SES-onset event: herpes zoster (grade 1) in 1 participant, onset 5 days before overnight procedure, "
     "resolved with valaciclovir by stimulation day, judged unrelated. 'Hallucinations began before SES' does NOT appear in the preprint",
     PRE, "p.6", VP,
     "See Discrepancy log #4."),
    ("Device-related incidents",
     "3 incidents across 3 participants, none precluding completion: (1) non-responsive event-tagging button on sound-generator console; "
     "(2) EEG-recording PC power insufficiency AFTER delivery, partial recording loss; (3) incorrect earphone inadvertently playing built-in environmental/rain sound, replaced",
     PRE, "p.6; detail p.18 (Equipment and Data Handling); p.12", VP, ""),
]

DISCREPANCIES = [
    (1, "Permutation p=0.067 removed as 'unverifiable' in v3 revision",
     "Removed from report/guide; treated as not in the paper",
     "Exact two-sided p=0.067 for both SUDs and intrusion IS in the preprint (p.9, Sensitivity Analyses); "
     "1/15 combinatorial floor",
     "Preprint p.9 governs — include, labelled exploratory",
     "'Exact permutation p=0.067 (smallest attainable with 15 assignments), exploratory.'"),
    (2, "Leave-one-out ranges misstated",
     "SUDs 0.006–0.077; intrusion 0.004–0.043",
     "SUDs 0.016–0.063 (2/4 crossed 0.05); intrusion 0.015–0.037 (all <0.05)",
     "Preprint p.9 + Supplementary Table S2 govern",
     "Quote only 0.016–0.063 / 0.015–0.037."),
    (3, "68.2% unit misstated as epochs",
     "\"68.2% of epochs in N3\" (and risk of reading as classifier accuracy)",
     "68.2% = 2,462/3,610 seconds of stimulation delivered during N3 (Table 2)",
     "Preprint Table 2, p.7 governs",
     "\"On average 68.2% of stimulation time fell in N3 (range 31.2–88.5%).\" Never 'accuracy'."),
    (4, "\"Hallucinations began before SES\"",
     "Claimed pre-SES onset of hallucinations",
     "Does not appear in preprint; only pre-SES-onset event was herpes zoster, 5 days before, unrelated (p.6)",
     "Preprint p.6 governs — delete the claim",
     "Report hallucinations per session (waking 2/6; morning-after 1/6)."),
    (5, "Duplicate p=0.015 called 'ambiguous'",
     "\"Whether within- or between-version is ambiguous\"",
     "Two separate comparisons, both p=0.015: within-B intrusion change −5.0 and between-version difference −7.0 (p.9). "
     "Oddity: within-B labelled Welch, unexplained",
     "Preprint p.9 governs",
     "\"Both comparisons are reported at p=0.015; both exploratory. Flag Welch label, don't guess.\"),

    (6, "Trial-registry vs preprint participant flow",
     "jRCT registry summary presents flow differently (e.g. assessed/enrolled/exclusions compressed)",
     "Preprint detailed flow: 13 consented → 5 excluded pre-development → 8 entered → 2 did not complete → 6 overnight + follow-up",
     "Preprint governs because Prof. Sakaguchi specified the May 2026 preprint; do not merge the two flows",
     "Use preprint flow only; mention registry only as registration jRCT1030230706."),

    (7, "NEW (this audit): overnight timing/dose phrasing unverified",
     "\"Lights out 22:00–23:00; 10 sounds × 60 s; first hour of N3 targeted\"",
     "Not found in preprint text or supplements S1–S3; verified dose is 30-s sequence repeated to 600-s cumulative cap gated on sustained N3 (pp.7, 17)",
     "Preprint governs — mark UNVERIFIED, do not assert",
     "Use the 600-s cap wording unless another citable source is produced."),

    (8, "NEW (this audit): PDS-5 group means unverified",
     "\"B −9.0 (SD 6.2) vs A −0.5 (SD 0.7)\"",
     "Main text gives only difference −8.5 (95% CI −22.3 to 5.3), no p-value (p.9); means/SDs not in text or S1–S3",
     "Preprint p.9 governs — means UNVERIFIED",
     "Quote difference + CI only."),
]

NAVY, BAND = "1F3864", "D9E2F3"
STATUS_FILL = {VP: "C6EFCE", VS: "DDEBF7", UN: "FFC7CE"}
STATUS_FONT = {VP: "006100", VS: "1F4E79", UN: "9C0006"}
thin = Side(style="thin", color="B4C6E7")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def style_sheet(ws, headers, widths, title):
    ws.title = title
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[1].height = 30
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.print_title_rows = "1:1"
    ws.oddHeader.center.text = "Kobe SES Fact Check Database — Ino et al., medRxiv 2026 (preprint)"
    ws.oddHeader.center.size = 9
    ws.oddFooter.center.text = "Page &P of &N"
    ws.oddFooter.center.size = 9


def add_rows(ws, rows, status_col=None):
    for r, row in enumerate(rows, start=2):
        ws.append(list(row))
        band = PatternFill("solid", fgColor=BAND) if r % 2 == 0 else None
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
            c.fill = PatternFill("solid", fgColor=STATUS_FILL[c.value])
            c.font = Font(name="Calibri", size=10, bold=True, color=STATUS_FONT[c.value])
        ws.row_dimensions[r].height = min(120, max(30, 15 * (int(maxlen) + 1)))


wb = Workbook()
wb.properties.title = "Kobe SES Fact Check Database"
wb.properties.creator = "verified against Ino et al. medRxiv preprint"
wb.properties.description = ("Phase 3 fact-check database. Source of truth: Ino K et al., "
    "Sound Exposure During Sleep (SES) in PTSD Patients, medRxiv preprint posted 4 May 2026, "
    "DOI 10.64898/2026.05.02.26352243v1, trial jRCT1030230706 (local 38-page PDF + "
    "supplementary Tables S1-S3). Page refs are PDF page numbers.")

ws = wb.active
style_sheet(ws, ["Claim", "Verified value", "Source", "Page/table/figure",
                 "Verification status", "Notes"],
            [38, 62, 30, 34, 20, 52], "Fact-check database")
add_rows(ws, ROWS, status_col=5)

ws2 = wb.create_sheet()
style_sheet(ws2, ["#", "Discrepancy", "Earlier / wrong version", "Correct version",
                  "Governing source & decision", "Wording to use"],
            [6, 42, 48, 58, 48, 52], "Discrepancy log")
add_rows(ws2, DISCREPANCIES)

ws3 = wb.create_sheet("About & how to use")
ws3.sheet_properties.pageSetUpPr.fitToPage = True
ws3.page_setup.orientation = "portrait"; ws3.page_setup.paperSize = ws3.PAPERSIZE_A4
ws3.page_setup.fitToWidth, ws3.page_setup.fitToHeight = 1, 1
ws3.column_dimensions["A"].width = 115
about = [
    ("Kobe SES Fact Check Database", 16, True),
    ("Phase 3 of the master instruction. Every row was checked against the local copy of the "
     "May 2026 medRxiv preprint (Ino K et al., Sound Exposure During Sleep (SES) in PTSD "
     "Patients: An Open-Label Feasibility Study; DOI 10.64898/2026.05.02.26352243v1; "
     "trial jRCT1030230706; 38 pages) and its three supplementary tables (S1 concomitant "
     "medications, S2 sensitivity analyses, S3 memantine). Page numbers are PDF page numbers.",
     11, False),
    ("How to use", 13, True),
    ("1. Before writing any number in the 2-page report, find its row here and copy the "
     "value and wording limits from Notes.\n"
     "2. VERIFIED (preprint) = found in the preprint text/table/figure cited. "
     "VERIFIED (supplement) = found in a supplementary table. UNVERIFIED = not found in the "
     "preprint or supplements supplied — do not assert it; either find a citable source or "
     "use the verified alternative in Notes.\n"
     "3. Check the Discrepancy log before reusing any older draft text: it lists the wrong "
     "values that must never come back.\n"
     "4. All symptom p-values are nominal/exploratory (no multiplicity correction, n=6, "
     "sequential versions, r=0.96 with enrolment month). Feasibility is the finding; "
     "efficacy is unproven.", 11, False),
    ("Counts", 13, True),
    (f"Fact-check rows: {len(ROWS)} "
     f"({sum(1 for r in ROWS if r[4]==VP)} verified in preprint, "
     f"{sum(1 for r in ROWS if r[4]==VS)} verified in supplement, "
     f"{sum(1 for r in ROWS if r[4]==UN)} unverified). "
     f"Discrepancy log entries: {len(DISCREPANCIES)}.", 11, False),
]
for i, (text, size, bold) in enumerate(about, start=1):
    c = ws3.cell(row=i, column=1, value=text)
    c.font = Font(name="Calibri", size=size, bold=bold,
                  color=NAVY if bold else "000000")
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws3.row_dimensions[i].height = 28 if bold else max(45, 15 * (len(text) // 105 + 1))

os.makedirs(os.path.dirname(OUT), exist_ok=True)
wb.save(OUT)
print("saved", OUT, "| rows", len(ROWS), "| discrepancies", len(DISCREPANCIES))