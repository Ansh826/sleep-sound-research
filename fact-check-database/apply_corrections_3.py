#!/usr/bin/env python3
"""Round-3 corrections (final full audit, 11 Dec 2026): add discrepancy-log
entries #17-27, one per audit correction, and fix the p=0.015 fact-check note
so no sentence anywhere still calls the identical p-values unexplained or an
oddity. No verified values changed. Fact-check rows stay at 47.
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
assert log.max_row == 17, log.max_row        # header + 16 entries
assert log.cell(row=17, column=1).value == 16

# 1. p=0.015 fact-check note: remove the "oddity / unexplained" framing.
for row in ws.iter_rows(min_row=2):
    if row[0].value == "PCL-5 intrusion \u2014 within-Version-B (second p=0.015)":
        old = row[5].value
        assert "Flag the oddity" in old, old
        row[5].value = ("Two separate comparisons can each round to p=0.015; both "
                        "exploratory. Do not call the duplicate 'ambiguous'.")
        print("fact note fixed:", row[0].value)
        break
else:
    raise AssertionError("p=0.015 fact row not found")

NEW = [
 (17, "p=0.015 framing: identical p-values called unexplained / an oddity",
  "\u201cThe preprint does not explain how the same p-value arises for both \u2014 flag that oddity\u201d (report, guide, manual, interview Q24)",
  "Two separate comparisons share p=0.015: within-Version-B intrusion change \u22125.0 and between-version difference \u22127.0; both exploratory. Two separate comparisons can each round to the same p-value; that on its own is not a mistake (preprint p.9)",
  "Preprint p.9 governs \u2014 no new explanation added; the shared rounded p-value is not an error",
  "\u201cBoth are exploratory; two separate comparisons can each round to p = 0.015.\u201d"),
 (18, "Memantine mechanistic language presented unattributed",
  "Memantine described as an NMDA-antagonist mechanistic confounder with no attribution, in report limitations, guide, manual (fact-check entry, limitations, controls checklist) and interview Q49/glossary",
  "The mechanistic wording is the preprint authors' own (Discussion, p.13): memantine is an NMDA receptor antagonist implicated in synaptic plasticity, memory reconsolidation and fear-extinction; the authors treat it as a substantive mechanistic confounder. No memantine-related effect was demonstrated; the design did not permit isolation of any memantine contribution",
  "Preprint Discussion/Limitations p.13 + Supplementary Table S3 (supp_dc3.docx) govern \u2014 attribute to the authors; state expressly that no memantine effect was demonstrated",
  "\u201cThe authors note memantine is an NMDA receptor antagonist \u2026 and treat it as a substantive mechanistic confounder \u2014 a potential confounding factor only; no memantine-related effect was demonstrated.\u201d"),
 (19, "Herpes zoster omitted from the report Safety paragraph",
  "Report Safety paragraph had no herpes zoster event (guide, manual and interview Q35 already carried it)",
  "One participant developed herpes zoster (CTCAE grade 1) with onset five days before the overnight procedure, which resolved with valaciclovir treatment by the day of overnight stimulation; judged unattributable to a specific cause and not considered related to the SES procedure (preprint p.6)",
  "Preprint p.6 (Results, Safety and Adverse Events) governs \u2014 added to report; valaciclovir-resolution clause added to guide, manual and interview Q35",
  "Report Safety: \u201cOutside the CTCAE PTSD-relevant symptom excerpt, one participant developed herpes zoster (CTCAE grade 1) \u2026 resolved with valaciclovir treatment by the day of overnight stimulation \u2026 not considered related to the SES procedure.\u201d"),
 (20, "Version dates stated as procedure dates instead of enrolment windows",
  "\u201cVersion A in September\u2013October 2024 and Version B in March\u2013June 2025\u201d (report, guide, manual When table, interview Versions row and Q9)",
  "Sep\u2013Oct 2024 and Mar\u2013Jun 2025 are enrolment windows; Version B procedures ran March\u2013August 2025 (preprint Methods)",
  "Preprint Methods governs \u2014 qualify every version-date range as enrolled, with the Version B procedure window stated",
  "\u201cVersion A participants enrolled in September\u2013October 2024 and Version B participants enrolled in March\u2013June 2025 (Version B procedures ran March\u2013August 2025).\u201d"),
 (21, "Guide flow-diagram label: '2 left after sound development'",
  "\u201c2 left after sound development; 6 did the overnight session\u201d",
  "Two participants left during sound development, before a final sound was finalised; 6 did the overnight session (preprint Participant Flow, Fig. 2 caption)",
  "Preprint p.4 + Fig. 2 caption govern",
  "\u201c2 left during sound development, before a final sound was finalised; 6 did the overnight session.\u201d"),
 (22, "Guide H10\u2013H13 phrasing implied short SWS was the reason for each exclusion",
  "\u201cshort deep sleep was among the reasons 4 of the 13 consenting people were turned away\u201d",
  "Four were excluded for \u2018other criteria including short SWS duration\u2019 (H10\u2013H13); short SWS is named as among those criteria, not established as the reason for each of the four (preprint p.4; Fig. 2 caption)",
  "Preprint p.4 + Fig. 2 caption govern",
  "\u201cFour were excluded for \u2018other criteria including short SWS duration\u2019 (H10\u2013H13) \u2014 short SWS is named as among those criteria, not established as the reason for each of the four.\u201d"),
 (23, "npj Mental Health Research acceptance claim unverifiable against assigned sources",
  "Guide, manual and interview stated a peer-reviewed version was accepted in npj Mental Health Research",
  "The claim occurs NOWHERE in the preprint or supplements S1\u2013S3 (supp_dc1.docx, supp_dc2.docx, supp_dc3.docx); it cannot be verified against the assigned sources",
  "Preprint + supplements govern \u2014 sentences DELETED from guide, manual and interview (report never made the claim)",
  "Do not state npj acceptance; cite the May 2026 preprint as the assignment source."),
 (24, "Device-incident shorthand imprecise (manual, interview Q35)",
  "\u201ca dead button on the sound console, a power failure on the EEG computer that lost part of a recording, and an earphone accidentally playing its own environmental sounds\u201d",
  "Non-responsive event-tagging button on the sound-generator console (did not register on the first three attempts, succeeded on the fourth); insufficient power to the EEG-recording PC after sound delivery, with partial recording loss; an earphone's built-in environmental sound (rain) playing inadvertently because the incorrect earphone had been attached, resolved by replacing the earphone (preprint p.6, p.18)",
  "Preprint p.6 + p.18 govern \u2014 report wording used verbatim",
  "Use the report's verified device-incident wording in full."),
 (25, "Diekelmann & Born (2010) reference added (report ref. 3)",
  "Report Intro stated sleep/N3 is involved in memory consolidation with no cited source",
  "Diekelmann, S. & Born, J. The memory function of sleep. Nat. Rev. Neurosci. 11, 114\u2013126 (2010). doi:10.1038/nrn2762 \u2014 preprint bibliography [61] AND PubMed PMID 20046194",
  "Verified twice: preprint bibliography [61] and PubMed PMID 20046194 \u2014 added as report ref. 3, cited in the Intro after \u2018involved in memory consolidation\u2019",
  "Ref. 3: Diekelmann & Born 2010, Nat. Rev. Neurosci. 11, 114\u2013126, doi:10.1038/nrn2762."),
 (26, "SUDs attribution; preprint's Wolpe (2018) citation not verified, not reproduced",
  "SUDs description carried no explicit source; preprint cites \u2018[71]. Wolpe, J. Subjective Units of Distress Scale. (2018)\u2019",
  "Wolpe (2018) is NOT verifiable: no journal/publisher/DOI, and Wolpe died in 1988, so a 2018 Wolpe publication is implausible. The verifiable form (Wolpe 1969 PsycTESTS, doi:10.1037/t05183-000) is a database record and was NOT added either",
  "Preprint Methods governs the SUDs description \u2014 first SUDs use in the report now reads \u2018as defined in the preprint's Methods\u2019; no SUDs reference added",
  "\u201cSubjective Units of Distress (SUDs), as defined in the preprint's Methods, \u2026\u201d Do not reproduce the Wolpe (2018) citation."),
 (27, "First-night-effects rationale removed (report Experiment 1)",
  "\u201cinclude an adaptation polysomnography night to reduce first-night effects\u201d",
  "First-night-effects rationale rests on Agnew et al. 1966, only partly verified (volume/pages unverified); no reference added",
  "Not verified \u2014 rationale deleted; \u2018include an adaptation polysomnography night\u2019 kept as a design choice",
  "\u201cinclude an adaptation polysomnography night.\u201d (no rationale attached)."),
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

assert log.max_row == 28, log.max_row  # header + 27 entries

# 2. About counts: fact rows unchanged (47), discrepancy entries now 27.
for row in about.iter_rows(min_row=1):
    c = row[0]
    if isinstance(c.value, str) and c.value.startswith("Fact-check rows:"):
        assert "Discrepancy log entries: 16." in c.value, c.value
        c.value = c.value.replace("Discrepancy log entries: 16.",
                                  "Discrepancy log entries: 27.")
        print("About counts updated:", c.value)
        break
else:
    raise AssertionError("About counts cell not found")

wb.properties.title = "Kobe SES Fact Check Database"
wb.save(P)
print("saved", P, "| fact rows 47 | discrepancy entries 27")
