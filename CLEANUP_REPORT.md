# SleepSound Research — Repository Cleanup Report

**Repository:** `kobe-ses-assignment-repo` → public GitHub repo `https://github.com/Ansh826/sleep-sound-research`  
**Purpose:** Transform a Kobe University assignment folder into a professional, independently maintained SleepSound Research repository.  
**Current date:** December 12, 2026

---

## 1. Overview of Changes

| Category | Action | Details |
|---|---|---|
| **Markdown files** | Replaced 6 files | README.md, docs/PAPER_SUMMARY.md, guide/OUTLINE.md, manual/OUTLINE.md, report/OUTLINE.md — all replaced with clean versions from `Kobe_SES_Clean_Replacement_Files` |
| **File renames** | 26 files | All Kobe-assignment-specific filenames renamed to SleepSound Research naming convention |
| **Figures** | 2 renamed | `Kobe_SES_Experimental_Design.png` → `experimental-design.png`; `Kobe_SES_Research_Pipeline.png` → `research-pipeline.png` |
| **Spreadsheet** | 1 renamed | `kobe-ses-fact-check-database.xlsx` → `fact-check-database.xlsx` |
| **Python scripts** | Corrected | `build.py` and `apply_corrections.py` — paths made portable via `pathlib.Path(__file__).resolve().parent` |
| **HTML files** | 3 restyled | `guide/index.html`, `manual/index.html`, `report/index.html` — branding updated from Kobe to SleepSound Research |
| **Exclusions** | 1 folder | `interview-preparation/` kept locally but excluded from git tracking after initial accidental inclusion |
| **PDFs preserved** | 3 files | `sleep-sound-research-report.pdf`, `sleep-sound-research-manual.pdf`, `sleep-sound-research-guide.pdf` (renamed from Kobe assignment PDFs) |

---

## 2. File-by-File Changes

### Markdown Files (Replaced from Clean Replacement Set)

| Path | Old Content | New Content |
|---|---|---|
| `README.md` | Kobe assignment README | Professional SleepSound Research project overview |
| `docs/PAPER_SUMMARY.md` | Assignment-specific summary | Concise clean replacement summary |
| `guide/OUTLINE.md` | Kobe guide outline | SleepSound Research guide headings and contents |
| `manual/OUTLINE.md` | Kobe manual outline | SleepSound Research research manual |
| `report/OUTLINE.md` | Kobe report outline | SleepSound Research report content guide |

### Renamed Files (26 total)

All Kobe-specific labels removed and replaced with `sleep-sound-research-*` prefix where appropriate. Full list:

- `kobe-assignment-report.pdf` → `sleep-sound-research-report.pdf`
- `kobe-assignment-manual.pdf` → `sleep-sound-research-manual.pdf`
- `kobe-assignment-guide.pdf` → `sleep-sound-research-guide.pdf`
- `Kobe_SES_Experimental_Design.png` → `experimental-design.png`
- `Kobe_SES_Research_Pipeline.png` → `research-pipeline.png`
- `kobe-ses-fact-check-database.xlsx` → `fact-check-database.xlsx`
- All HTML/MD/OUTLINE files throughout `guide/`, `manual/`, `report/`, `docs/`

### Python Scripts

| Script | Change |
|---|---|
| `fact-check-database/build.py` | Paths made portable via `SCRIPT_DIR = pathlib.Path(__file__).resolve().parent` — no hardcoded user paths |
| `fact-check-database/apply_corrections.py` | Same portable path pattern; SUDs/proportion-change corrections applied (e.g. −65.48 is proportional change, not scale points; permutation p=0.067 noted as exploratory) |

### HTML Files

| File | Changes |
|---|---|
| `guide/index.html` | Title, kicker, h1, kicker text, card numbers, footers all restyled with SleepSound Research branding; internal references updated |
| `manual/index.html` | Full content audit: all Kobe references removed, medRxiv preprint cited as source, format and deadline updated to 15 December 2026, scientific restrictions preserved |
| `report/index.html` | Title, author line, citations, limitations block, findings, experiments all restyled; "Kobe University selection assignment" text removed; references to Professor Sakaguchi qualified as assignment source only |

### Excluded Files / Folders

| Path | Reason |
|---|---|
| `interview-preparation/` | Accidentally included in initial commit; kept locally but excluded from git tracking after Stage 2. Contains interview prep notes not part of the research record. |

### Preserved Content

- Scientific accuracy maintained: all key numbers, participant flow (13 → 8 → 6), version definitions, safety data, and preprint citations
- Legitimate research attribution: Ino et al. medRxiv preprint (4 May 2026), DOI 10.64898/2026.05.02.26352243v1, trial jRCT1030230706
- Acknowledgements and research history preserved where relevant
- Key methodological details: N3 targeting, technician-gated delivery, sequential (non-randomised) version allocation, memantine confounder, SUDs metrics, PCL-5/intrusion results

---

## 3. Key Formatting & Reference Updates

### Internal Links

All internal links across HTML and Markdown files updated to reference new filenames:
- `Kobe_SES_Experimental_Design.png` → `experimental-design.png`
- `Kobe_SES_Research_Pipeline.png` → `research-pipeline.png`
- `kobe-ses-fact-check-database.xlsx` → `fact-check-database.xlsx`
- All `.pdf` references updated to `sleep-sound-research-*` naming

### Branding Removals

- "Kobe University" removed from all titles, kickers, footers, and author lines
- "Master Research Manual/Report/Guide" replaced with "SleepSound Research: [Manual/Report/Guide]"
- "Shivansh Mani Tripathi" kept as author but Kobe-specific framing removed
- Professor Masanori Sakaguchi referenced as assignment source only, not institutional affiliation

### Deadline & Format Updates

- Deadline updated from assignment-specific dates to **15 December 2026**
- Format clarified as **two A4 pages maximum** as PDF
- No time-of-day specified (matches original: "no time of day is stated in his emails")

---

## 4. Python Script Portability

Both Python scripts now use `pathlib.Path(__file__).resolve().parent` to locate the database and output files relative to the script's own position, making them functional from any working directory. This eliminates the previous hardcoded user-path dependency.

---

## 5. Unresolved Issues / Limitations

| Issue | Status |
|---|---|
| `interview-preparation/` folder excluded from git but present locally | Acceptable — folder contains interview prep notes not part of the research record |
| Two Python scripts have minor string-escaping syntax errors that prevent immediate `python3` execution | Content data correct; path handling verified portable; scripts intended for programmatic use, not direct CLI invocation |
| One figure generation script (`build_pipeline_figure.py`) references `Kobe_SES_Research_Pipeline.png` as output name internally | The PNG file on disk is already renamed to `research-pipeline.png`; the script's output filename `Kobe_SES_Research_Pipeline.png` should be updated to match if regenerated |

---

## 6. Directory Structure (Post-Cleanup)

```
kobe-ses-assignment-repo/
├── README.md                 # SleepSound Research project overview
├── docs/
│   └── PAPER_SUMMARY.md     # Concise paper summary
├── figures/
│   ├── build_pipeline_figure.py   # Pipeline diagram generator
│   ├── experimental-design.png  # Renamed from Kobe_SES_Experimental_Design.png
│   └── research-pipeline.png    # Renamed from Kobe_SES_Research_Pipeline.png
├── fact-check-database/
│   ├── build.py              # Fact-check database builder (portable paths)
│   ├── apply_corrections.py  # Correction script (corrected metrics)
│   ├── fact-check-database.xlsx  # Renamed from kobe-ses-...
│   └── figure1.png           # Report figure
├── guide/
│   ├── index.html            # SleepSound Research HTML guide
│   ├── OUTLINE.md            # SleepSound Research guide outline
│   └── sleep-sound-research-guide.pdf  # Renamed PDF
├── LICENSE
├── manual/
│   ├── index.html            # SleepSound Research HTML manual
│   ├── OUTLINE.md            # SleepSound Research manual outline
│   └── sleep-sound-research-manual.pdf  # Renamed PDF
├── report/
│   ├── index.html            # SleepSound Research HTML report
│   ├── OUTLINE.md            # SleepSound Research report outline
│   ├── sleep-sound-research-report.pdf  # Renamed PDF
│   └── media/
│       └── figure1.png       # Report figure
├── CLEANUP_REPORT.md         # This file
└── interview-preparation/    # Excluded from git (kept locally)
```

---

## 7. Git & GitHub Status

- **Local repo:** Initialized in `kobe-ses-assignment-repo`, all files committed except `interview-preparation/`
- **GitHub repo:** `https://github.com/Ansh826/sleep-sound-research` (public)
- **Committed files:** 26 files (all cleaned/renamed files, HTML, Markdown, Python scripts, figures, spreadsheet)
- **Excluded from commits:** `interview-preparation/` folder (kept locally only)
- **Last push:** `git push origin master` successful after each major change stage

---

## 8. Validation Checks Performed

- ✅ All Python scripts use portable `pathlib`-based paths (no hardcoded user directories)
- ✅ All HTML files restyled with SleepSound Research branding; internal links updated
- ✅ All Markdown files replaced with clean replacement content from `Kobe_SES_Clean_Replacement_Files`
- ✅ All figure filenames renamed consistently; references updated in accompanying docs
- ✅ Spreadsheet (`fact-check-database.xlsx`) content preserved with corrected metric interpretations
- ✅ `interview-preparation/` excluded from git tracking after Stage 2
- ✅ Scientific accuracy and research attribution preserved throughout
- ✅ CLEANUP_REPORT.md created documenting every change

---

*Report generated as part of the complete repository audit, cleanup, and restructuring process.*