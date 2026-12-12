import copy, math, pathlib
import openpyxl

P = pathlib.Path.home()/"workspace/goals/kobe-selection-assignment/files/kobe-ses-fact-check-database/kobe-ses-fact-check-database.xlsx"
wb = openpyxl.load_workbook(P)
ws = wb["Fact-check database"]
log = wb["Discrepancy log"]
about = wb["About & how to use"]

def set_row(sheet, r, values):
    for c, v in enumerate(values, 1):
        if v is not None:
            sheet.cell(row=r, column=c).value = v

def append_row(sheet, values):
    r = sheet.max_row + 1
    # copy style from previous data row (keeps banding/borders/fonts)
    for c in range(1, len(values)+1):
        src = sheet.cell(row=r-1, column=c)
        dst = sheet.cell(row=r, column=c)
        dst.value = values[c-1]
        dst.font = copy.copy(src.font); dst.fill = copy.copy(src.fill)
        dst.alignment = copy.copy(src.alignment); dst.border = copy.copy(src.border)
        dst.number_format = src.number_format
    return r

def height(sheet, r):
    widths = [sheet.column_dimensions[openpyxl.utils.get_column_letter(c)].width or 10
              for c in range(1, sheet.max_column+1)]
    lines = 1
    for c, w in enumerate(widths, 1):
        v = sheet.cell(row=r, column=c).value
        if isinstance(v, str):
            lines = max(lines, math.ceil(len(v)/max(w-1, 5)))
    sheet.row_dimensions[r].height = min(max(30, lines*15), 180)

PRE = "Ino et al., medRxiv preprint (4 May 2026)"

# --- correct existing rows ---
set_row(ws, 6, [None,
 "5 excluded prior to sound creation: 4 for “other criteria including short SWS duration” (H10–H13) and 1 for a low Posttraumatic Diagnostic Scale score",
 None, None, None,
 "Do NOT state all four were excluded for short SWS — the preprint wording is “other criteria including short SWS duration”. Keep separate from the 2 who later did not complete sound development."])
set_row(ws, 8, [None,
 "2 of 8 did not proceed: H06 ineligible at confirmatory recording (insufficient SWS); H05 dropped out before the overnight session, with NO reason given. H07 is an unused identifier (technical issue) and is not counted in n=13",
 None, None, None,
 "Not both simple “withdrawals”, and never “two withdrew, anxious about the overnight stay or the trauma sounds” — that reason appears nowhere in the preprint."])
set_row(ws, 18, [None, None, None, None, None,
 "Do not assert in the report; removed from the submission documents. Verified alternative: 30-s sequence repeated to 600-s cumulative cap, gated on sustained N3 (p.7, p.17). If these details came from another source, cite that source separately."])
set_row(ws, 21, ["Sleep architecture — home screening vs P1 unit (SES night)",
 "N3: no detected difference between home screening and the P1 unit (p=0.95, Figure 3h, paired t-test) — NOT proof of equivalence. Significantly greater in the P1 unit: total sleep time p=0.045, N1 p=0.028, N2 p=0.007. Not significant: sleep latency p=0.085, sleep efficiency p=0.207, arousal index p=0.232, WASO p=0.147, REM duration p=0.675, REM latency p=0.135",
 None, "p.7; Figure 3h (caption p.25)", None,
 "Home-screening vs SES-night comparison, NOT Version A vs B. “Sleep preserved” must carry the clause that TST/N1/N2 were significantly greater in the unit and that p=0.95 is no detected difference, not equivalence."])
set_row(ws, 23, [None, None, None,
 "p.7 (SUDs); abstract p.1 (rounded −65.5%); Supplementary Table S2 (supp_dc2.docx)", None,
 "NOT a 65.48-point drop on the SUDs scale (conventionally rated 0–100; that range is not stated in the preprint — see SUDs scale row). See permutation row before calling it significant."])
set_row(ws, 24, [None,
 "Version B change −13.5 (SD 10.4) vs Version A +0.5 (SD 0.7); Welch difference −14.00; 95% CI −30.42 to +2.42 (main text rounds to −30.4 to +2.4); nominal p=0.073 — NOT statistically significant (CI includes zero)",
 None, "pp.8–9 (PCL-5); Fig.5a; Supplementary Table S2 (supp_dc2.docx)", None, None])
set_row(ws, 25, [None,
 "Version B change −5.0 (SD 2.4) vs Version A +2.0 (SD 1.4); difference −7.00; 95% CI −11.61 to −2.39 (main text rounds to −11.6 to −2.4); p=0.015; exploratory",
 None, "p.9 (PCL-5); Fig.5b; abstract p.1; Supplementary Table S2 (supp_dc2.docx)", None, None])
set_row(ws, 28, [None, None, None, None, None,
 "PDS-5 = past-month window vs PCL-5 past-week; not interchangeable (p.9). Quote this difference and CI only — group means are not reported (next row)."])
set_row(ws, 29, [None,
 "Not stated in the preprint or supplements S1–S3: the preprint reports ONLY the difference −8.5 (95% CI −22.3 to +5.3), with no p-value",
 None, None, None,
 "Do not present these means/SDs as preprint-verified; removed from the submission documents. The difference row above is verified."])
set_row(ws, 30, [None,
 "Exact two-sided permutation p=0.067 for BOTH SUDs and PCL-5 intrusion (rank 1/15 for each in Supplementary Table S2); the observed difference was the single most extreme of only 15 possible assignments (C(6,2)), so 1/15 ≈ 0.067 is the smallest attainable p in this design; nominal Welch p-values descriptive only",
 None, "p.9 (Sensitivity Analyses for Statistical Robustness); methods p.20; Supplementary Table S2 (supp_dc2.docx)", None, None])
set_row(ws, 31, [None,
 "Exact two-sided permutation p=0.133 (rank 2/15); Welch difference −14.00, 95% CI −30.42 to +2.42, p=0.073; leave-one-out p range 0.097–0.217",
 "Supplementary Table S2 (supp_dc2.docx); consistent with preprint p.9/p.19 rationale", None, None, None])
set_row(ws, 32, [None, None, None, "p.9; Supplementary Table S2 (supp_dc2.docx)", None, None])
set_row(ws, 33, [None, None, None, "p.9; Supplementary Table S2 (supp_dc2.docx)", None, None])
set_row(ws, 38, ["Memantine co-medication (mechanistic confounder)",
 "Half the cohort on stable memantine therapy at enrolment: 3 of 6 participants (H01, H08, H14), doses unchanged throughout. Memantine is an NMDA receptor antagonist and is flagged by the authors as a substantive mechanistic confounder. Formal testing by memantine status was underpowered (minimum two-sided exact permutation p=0.10) and is not reported; Supplementary Table S3 gives per-participant outcomes",
 PRE + "; Supplementary Table S3 (supp_dc3.docx); concomitant medications in Supplementary Table S1 (supp_dc1.docx)",
 "Discussion / Limitations p.13; Supplementary Table S3 (supp_dc3.docx); Supplementary Table S1 (supp_dc1.docx)",
 None,
 "Belongs in the report limitations. Descriptive per-participant sensitivity only — no inferential test by memantine status."])
set_row(ws, 41, [None,
 "Day 22 (morning after SES): three CTCAE grade 1 events across two participants — transient hallucinations in one; mild irritability and mild headache in another. Judged related to the underlying disease rather than SES; resolved within the same day; absent at follow-up",
 None, None, None, None])
set_row(ws, 42, ["Safety — herpes zoster (pre-SES onset)",
 "Herpes zoster (grade 1) in 1 participant, onset 5 days before the overnight procedure, resolved with valaciclovir by stimulation day, judged unrelated. It was the only adverse event outside the PTSD-symptom list; waking-session agitation/hallucinations also occurred before the overnight session, so do not call it the only pre-SES event overall. “Hallucinations began before SES” does NOT appear in the preprint",
 None, None, None, "See Discrepancy log #4."])

# --- add missing rows ---
new_rows = [
 ["Equipment — EEG and other measures",
  "Home EEG: portable InSomnograf system (S'UIMIN Inc.). Other measures recorded with Empatica EmbracePlus",
  PRE, "Methods (equipment / home recording)", "VERIFIED (preprint)",
  "Name the equipment in the pipeline figure. Do not imply the home device staged sleep autonomously for delivery — overnight delivery was technician-controlled (see delivery row)."],
 ["Assignment deadline wording",
  "15 December 2026 — submit well before end of day. Professor Sakaguchi's 1 December 2026 email says only “two weeks from today” and his 4 December 2026 email says only “due on December 15”; NO time of day (no 18:00) is stated in his emails",
  "Prof. Sakaguchi's emails of 1 and 4 December 2026",
  "Email 1 Dec 2026 (“two weeks from today”); email 4 Dec 2026 (“due on December 15”)",
  "VERIFIED (emails)",
  "The 18:00 cutoff is not in his emails — corrected in the discrepancy log. Record the deadline as 15 December 2026 and submit well before end of day."],
 ["SUDs scale range (0–100)",
  "The 0–100 range is NOT stated in the preprint; SUDs is conventionally rated 0–100",
  PRE + " (searched; range not stated)", "— (no page/table/figure states the range)", "UNVERIFIED",
  "If the 0–100 range is mentioned, label it as the conventional scale, not as a preprint-reported value. The −65.48 result is a difference in proportional change, not scale points."],
 ["PCL-5 instrument citation",
  "Blevins, C. A., et al. J. Trauma. Stress 28, 489–498 (2015) — preprint bibliography [66]",
  PRE, "Bibliography [66]", "VERIFIED (preprint)",
  "Use this citation for the PCL-5. Any “Weathers et al. 2013” PCL-5 citation is wrong and must be replaced with Blevins et al. 2015."],
 ["Supplementary tables — where each lives",
  "Supplementary Table S1 (concomitant medications) is in supp_dc1.docx; Supplementary Table S2 (sensitivity analyses: Welch differences/CIs/p, permutation ranks and p, leave-one-out ranges) is in supp_dc2.docx; Supplementary Table S3 (memantine per-participant outcomes) is in supp_dc3.docx",
  "Supplementary files supp_dc1.docx, supp_dc2.docx, supp_dc3.docx (checked directly)",
  "Table S1 in supp_dc1.docx; Table S2 in supp_dc2.docx; Table S3 in supp_dc3.docx",
  "VERIFIED (supplement)",
  "S2 values: PCL-5 total diff −14.00, CI −30.42 to 2.42, p=0.073, perm rank 2/15, perm p=0.133, LOO 0.097–0.217; intrusion diff −7.00, CI −11.61 to −2.39, p=0.015, rank 1/15, perm p=0.067, LOO 0.015–0.037; SUDs diff −65.48, CI −104.24 to −26.72, p=0.012, rank 1/15, perm p=0.067, LOO 0.016–0.063."],
]
for row in new_rows:
    append_row(ws, row)

# --- discrepancy log: update 7/8, append new entries ---
log.cell(row=8, column=5).value = "Preprint governs — mark UNVERIFIED, do not assert; removed from the submission documents"
log.cell(row=9, column=5).value = "Preprint p.9 governs — means UNVERIFIED; removed from the submission documents"
entries = [
 ["Deadline time “18:00” corrected",
  "“Deadline 15 December 2026, 18:00” stated as if from Prof. Sakaguchi",
  "His 1 Dec 2026 email says only “two weeks from today”; his 4 Dec 2026 email says only “due on December 15”. No time of day is stated",
  "Prof. Sakaguchi's emails govern — the 18:00 claim is corrected/removed",
  "“Due 15 December 2026 — submit well before end of day.” Never attribute 18:00 to his emails."],
 ["Participant-flow detail corrected",
  "“4 excluded for short SWS”; “two withdrew, anxious about the overnight stay or the trauma sounds”",
  "Four exclusions were “other criteria including short SWS duration” (H10–H13); H06 ineligible at confirmatory recording (insufficient SWS); H05 dropped out before the overnight session with no reason given; H07 unused identifier (technical issue), not in n=13",
  "Preprint participant flow governs",
  "Quote the “other criteria including short SWS duration” wording; give no reason for H05."],
 ["Memantine, sleep architecture and morning-after detail completed",
  "Memantine absent from report limitations; sleep described simply as “preserved”; morning events without Day 22/grade detail",
  "Memantine 3/6 (H01, H08, H14), stable, NMDA antagonist, substantive mechanistic confounder (Discussion; Table S3, supp_dc3.docx). N3 p=0.95 = no detected difference, not equivalence; TST/N1/N2 greater in P1 unit (p=0.045/0.028/0.007). Day 22: three CTCAE grade 1 events, two participants, disease-related, resolved same day",
  "Preprint + Supplementary Table S3 (supp_dc3.docx) govern",
  "Include memantine in limitations; add the TST/N1/N2 clause wherever sleep is called preserved."],
 ["Equipment and SUDs scale rows added",
  "Equipment unnamed; SUDs “0–100” presented as if from the preprint",
  "Home EEG InSomnograf (S'UIMIN Inc.); other measures Empatica EmbracePlus. The 0–100 SUDs range is not stated in the preprint (conventional scale only)",
  "Preprint governs; SUDs range marked UNVERIFIED as a preprint claim",
  "Name InSomnograf/EmbracePlus; label 0–100 as conventional if used."],
 ["“Single-centre” qualified; PCL-5 citation fixed",
  "Unqualified “single-centre”; “Weathers et al. 2013” PCL-5 reference",
  "Single overnight site (P1 unit) only — recruitment was multi-provider. PCL-5 citation is Blevins, C. A., et al. J. Trauma. Stress 28, 489–498 (2015), preprint bibliography [66]",
  "Preprint governs",
  "“Overnight SES at a single site; recruitment multi-provider.” Cite Blevins et al. 2015."],
 ["Supplement citations confirmed against .docx files",
  "Supplementary Tables S1–S3 cited without file-level confirmation",
  "S1 concomitant medications in supp_dc1.docx; S2 sensitivity analyses in supp_dc2.docx (exact Welch/CI/p, permutation rank/p and LOO ranges now in the rows); S3 memantine in supp_dc3.docx (3/6 stable, doses unchanged, formal testing underpowered, minimum exact permutation p=0.10, not reported)",
  "supp_dc1.docx / supp_dc2.docx / supp_dc3.docx checked directly govern supplement claims",
  "Cite S2 for permutation/LOO detail and S3 for memantine per-participant outcomes."],
 ["Herpes zoster wording narrowed",
  "“Only pre-SES-onset event: herpes zoster”",
  "Only adverse event outside the PTSD-symptom list; waking agitation/hallucinations also preceded the overnight session",
  "Preprint p.6 governs",
  "Say “only AE outside the PTSD-symptom list”, not “only pre-SES event”."],
]
for e in entries:
    append_row(log, [log.max_row, *e])  # max_row = next # (header + entries)

# --- About sheet ---
about["A2"].value = ("Phase 3 of the master instruction. Every row was checked against the local copy of the May 2026 medRxiv preprint "
 "(Ino K et al., Sound Exposure During Sleep (SES) in PTSD Patients: An Open-Label Feasibility Study; DOI 10.64898/2026.05.02.26352243v1; "
 "trial jRCT1030230706; 38 pages), its three supplementary tables (S1 concomitant medications in supp_dc1.docx, S2 sensitivity analyses in "
 "supp_dc2.docx, S3 memantine in supp_dc3.docx), and — for the deadline row only — Professor Sakaguchi's emails of 1 and 4 December 2026. "
 "Page numbers are PDF page numbers. Deadline: 15 December 2026, submit well before end of day (no time of day is stated in his emails).")
about["A4"].value = ("1. Before writing any number in the 2-page report, find its row here and copy the value and wording limits from Notes.\n"
 "2. VERIFIED (preprint) = found in the preprint text/table/figure cited. VERIFIED (supplement) = found in a supplementary table (.docx file named in the row). "
 "VERIFIED (emails) = found in Professor Sakaguchi's emails. UNVERIFIED = not found in the preprint or supplements supplied — do not assert it; either find a citable source or use the verified alternative in Notes.\n"
 "3. Check the Discrepancy log before reusing any older draft text: it lists the wrong values that must never come back.\n"
 "4. All symptom p-values are nominal/exploratory (no multiplicity correction, n=6, sequential versions, r=0.96 with enrolment month). Feasibility is the finding; efficacy is unproven.")
# counts computed from sheet
from collections import Counter
statuses = Counter(ws.cell(row=r, column=5).value for r in range(2, ws.max_row+1))
total = ws.max_row - 1
about["A6"].value = (f"Fact-check rows: {total} ({statuses.get('VERIFIED (preprint)',0)} verified in preprint, "
 f"{statuses.get('VERIFIED (supplement)',0)} verified in supplement, {statuses.get('VERIFIED (emails)',0)} verified in emails, "
 f"{statuses.get('UNVERIFIED',0)} unverified). Discrepancy log entries: {log.max_row-1}.")
print(statuses, total, log.max_row-1)

for sheet in (ws, log):
    for r in range(2, sheet.max_row+1):
        height(sheet, r)
    sheet.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(sheet.max_column)}1"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
for r in range(1, about.max_row+1):
    v = about.cell(row=r, column=1).value
    if isinstance(v, str):
        about.row_dimensions[r].height = min(max(18, math.ceil(len(v)/112)*15), 120)
wb.properties.title = "Kobe SES Fact Check Database"
wb.save(P)
print("saved", P)
