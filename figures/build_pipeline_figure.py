#!/usr/bin/env python3
"""Regenerate Kobe_SES_Research_Pipeline.png (1920x1280) deterministically.

Recreated in matplotlib 3.6.3 (no original generation script was found).
Layout matched visually from the previous PNG:
  - dark-navy participant-flow banner on top (13 -> 8 -> 6)
  - Stage 1-4 across the top row, Stage 8-5 across the bottom row
  - dashed AI-validation box in the middle (unchanged)
  - source footer at the bottom
FIX applied here (Stage 4 box only): real-time technician staging text,
new Inputs/Outputs, and a grey post-hoc-scoring note at the bottom of
the Stage 4 box. Nothing else was changed.
"""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Polygon

OUT = "Kobe_SES_Research_Pipeline.png"

TEAL = "#1E7A6E"
NAVY = "#1B2342"
BODY = "#EDF3F3"
EDGE = "#1E7A6E"
GREY = "#5A5A5A"
FOOT = "#6B7280"

W, H = 19.2, 12.8
fig = plt.figure(figsize=(W, H), dpi=100)
ax = fig.add_axes([0, 0, 1, 1])
ax.set_xlim(0, 1)
ax.set_ylim(0, 1)
ax.axis("off")
ax.set_facecolor("white")

# ---- Top banner -------------------------------------------------------
banner = FancyBboxPatch((0.012, 0.905), 0.976, 0.083,
                        boxstyle="round,pad=0.004,rounding_size=0.012",
                        facecolor=NAVY, edgecolor=TEAL, linewidth=3)
ax.add_patch(banner)
ax.text(0.5, 0.9465,
        "Participant Flow:   13 consented  \u2192  8 entered sound development  \u2192  6 completed overnight SES",
        ha="center", va="center", color="white", fontsize=21, fontweight="bold")

# ---- Stage boxes ------------------------------------------------------
BOX_W = 0.238
XS = [0.012, 0.258, 0.504, 0.750]
ROW1_Y0, ROW1_Y1 = 0.555, 0.875
ROW2_Y0, ROW2_Y1 = 0.075, 0.395
HDR_H = 0.078  # header height in figure coords

def stage_box(x, y0, y1, number, title, header_color, lines):
    """lines: list of (text, fontsize, style, color, extra_leading) tuples.
    Text may contain \n for manual line breaks. First line starts just
    below the header."""
    ax.add_patch(FancyBboxPatch((x, y0), BOX_W, y1 - y0,
                                boxstyle="round,pad=0.002,rounding_size=0.008",
                                facecolor=BODY, edgecolor=EDGE, linewidth=2))
    # header (rounded top only in effect: draw full rounded patch over top)
    ax.add_patch(FancyBboxPatch((x, y1 - HDR_H), BOX_W, HDR_H,
                                boxstyle="round,pad=0.002,rounding_size=0.008",
                                facecolor=header_color, edgecolor=header_color, linewidth=0))
    # square off the header's bottom corners by overpainting a plain rect
    ax.add_patch(plt.Rectangle((x + 0.002, y1 - HDR_H), BOX_W - 0.004, 0.02,
                               facecolor=header_color, edgecolor="none"))
    ax.text(x + BOX_W / 2, y1 - 0.018, f"Stage {number}",
            ha="center", va="top", color="white", fontsize=11.5, fontweight="bold")
    ax.text(x + BOX_W / 2, y1 - 0.038, title,
            ha="center", va="top", color="white", fontsize=13.5, fontweight="bold")
    y = y1 - HDR_H - 0.014
    for item in lines:
        text, fs, style, color, gap = item[:5]
        weight = item[5] if len(item) > 5 else "normal"
        n = text.count("\n") + 1
        ax.text(x + 0.011, y, text, ha="left", va="top",
                fontsize=fs, style=style, color=color, linespacing=1.35,
                fontweight=weight)
        y -= 0.0165 * n * (fs / 11.0) + gap
    return y

B = ("bold",)
# Stage 1
stage_box(XS[0], ROW1_Y0, ROW1_Y1, 1, "Participant screening", TEAL, [
    ("Inputs:", 11, "normal", "black", 0.0, "bold"),
    ("Referrals from multiple psychiatric care\nproviders; eligibility criteria; informed\nconsent", 11, "normal", "black", 0.006),
    ("Outputs:", 11, "normal", "black", 0.0, "bold"),
    ("Eligible participants; screening records;\nbaseline measurements", 11, "normal", "black", 0.0),
])
# Stage 2
stage_box(XS[1], ROW1_Y0, ROW1_Y1, 2, "Personalised sound\ndevelopment", NAVY, [
    ("Inputs:", 11, "normal", "black", 0.0, "bold"),
    ("Candidate sound recordings; participant\nSUDs ratings; clinical assessment", 11, "normal", "black", 0.006),
    ("Outputs:", 11, "normal", "black", 0.0, "bold"),
    ("Selected personalised sound; sound\nmetadata; selection rationale", 11, "normal", "black", 0.0),
])
# Stage 3
stage_box(XS[2], ROW1_Y0, ROW1_Y1, 3, "EEG acquisition", TEAL, [
    ("Inputs:", 11, "normal", "black", 0.0, "bold"),
    ("Enrolled participants; InSomnograf home\nEEG (S'UIMIN Inc.); overnight recording\nvia S'UIMIN's advanced recording systems;\nskin conductance and pulse (Empatica\nEmbracePlus)", 11, "normal", "black", 0.006),
    ("Outputs:", 11, "normal", "black", 0.0, "bold"),
    ("Raw EEG; skin conductance and pulse data", 11, "normal", "black", 0.0),
])
# Stage 4 -- FIXED BOX ONLY
stage_box(XS[3], ROW1_Y0, ROW1_Y1, 4, "Sleep-stage identification", NAVY, [
    ("Real-time staging by the on-site sleep\ntechnician; an epoch counts as N3 when at\nleast 90% of its 30 seconds are judged N3.",
     11, "italic", "black", 0.006),
    ("Inputs:", 11, "normal", "black", 0.0, "bold"),
    ("Overnight EEG; 30-second epochs.", 11, "normal", "black", 0.006),
    ("Outputs:", 11, "normal", "black", 0.0, "bold"),
    ("Technician's N3 judgement; N3 onset\ntimestamps.", 11, "normal", "black", 0.0),
])
# grey post-hoc note pinned at the bottom of the Stage 4 box
ax.text(XS[3] + 0.011, ROW1_Y0 + 0.052,
        "Post-hoc AASM-based scoring (epochs aligned to\nsound onset) was used only to calculate % of\nstimulation in N3.",
        ha="left", va="top", fontsize=9.5, style="italic", color=GREY, linespacing=1.35)

# Stage 5 (bottom right)
stage_box(XS[3], ROW2_Y0, ROW2_Y1, 5, "Controlled sound delivery", TEAL, [
    ("30-second sequences; playback after 90 s\nsustained SWS; cumulative cap 600 s;\nmanual technician control",
     11, "italic", "black", 0.006),
    ("Inputs:", 11, "normal", "black", 0.0, "bold"),
    ("Selected sound; N3 detection; delivery\nrules; safety constraints", 11, "normal", "black", 0.006),
    ("Outputs:", 11, "normal", "black", 0.0, "bold"),
    ("Sound delivery timestamps; sleep-stage\nlog; intervention logs", 11, "normal", "black", 0.0),
])
# Stage 6
stage_box(XS[2], ROW2_Y0, ROW2_Y1, 6, "Safety monitoring", NAVY, [
    ("Inputs:", 11, "normal", "black", 0.0, "bold"),
    ("Arousals; sleep disruption; distress;\nadverse events", 11, "normal", "black", 0.006),
    ("Outputs:", 11, "normal", "black", 0.0, "bold"),
    ("Arousal and adverse-event records;\nstopping decisions", 11, "normal", "black", 0.0),
])
# Stage 7
stage_box(XS[1], ROW2_Y0, ROW2_Y1, 7, "Outcome assessment", TEAL, [
    ("Inputs:", 11, "normal", "black", 0.0, "bold"),
    ("SUDs; PCL-5; sleep architecture; safety\noutcomes", 11, "normal", "black", 0.006),
    ("Outputs:", 11, "normal", "black", 0.0, "bold"),
    ("Pre/post SUDs and PCL-5 scores; sleep\nsummary measures", 11, "normal", "black", 0.0),
])
# Stage 8
stage_box(XS[0], ROW2_Y0, ROW2_Y1, 8, "Statistical analysis", NAVY, [
    ("Welch tests; exact permutation p = 0.067;\nleave-one-out", 11, "italic", "black", 0.006),
    ("Inputs:", 11, "normal", "black", 0.0, "bold"),
    ("Outcome data; participant-level values", 11, "normal", "black", 0.006),
    ("Outputs:", 11, "normal", "black", 0.0, "bold"),
    ("Effect sizes; confidence intervals;\nsensitivity analyses", 11, "normal", "black", 0.0),
])

# ---- Arrows between boxes (row 1, pointing right) --------------------
def right_arrow(x, y):
    ax.add_patch(Polygon([(x, y + 0.010), (x, y - 0.010), (x + 0.011, y)],
                         closed=True, facecolor=TEAL, edgecolor=TEAL))
for x in (0.250, 0.496, 0.742):
    right_arrow(x, 0.715)
# ---- Arrows between boxes (row 2, pointing left) ---------------------
def left_arrow(x, y):
    ax.add_patch(Polygon([(x, y + 0.010), (x, y - 0.010), (x - 0.011, y)],
                         closed=True, facecolor=TEAL, edgecolor=TEAL))
for x in (0.250, 0.496, 0.742):
    left_arrow(x, 0.235)
# ---- Down arrow Stage 4 -> Stage 5 ------------------------------------
ax.annotate("", xy=(0.869, 0.405), xytext=(0.869, 0.555),
            arrowprops=dict(arrowstyle="-|>", color=TEAL, lw=2.5,
                            mutation_scale=22))
# ---- Dashed AI box (unchanged) ---------------------------------------
ax.add_patch(FancyBboxPatch((0.405, 0.435), 0.355, 0.090,
                            boxstyle="round,pad=0.002,rounding_size=0.008",
                            facecolor="white", edgecolor=TEAL, linewidth=2,
                            linestyle=(0, (8, 5))))
ax.text(0.5825, 0.480,
        "AI sleep classifier \u2014 technical validation only;\ndid not control playback",
        ha="center", va="center", fontsize=12, style="italic", color=TEAL)
# small arrow from AI box up to Stage 4 bottom
ax.annotate("", xy=(0.775, 0.552), xytext=(0.742, 0.528),
            arrowprops=dict(arrowstyle="-|>", color=TEAL, lw=2,
                            mutation_scale=18))

# ---- Footer ------------------------------------------------------------
ax.text(0.5, 0.028,
        "Source: Ino K et al., Sound Exposure During Sleep (SES) in PTSD Patients: An Open-Label Feasibility Study. medRxiv 2026, DOI 10.64898/2026.05.02.26352243v1",
        ha="center", va="center", fontsize=10.5, color=FOOT)

fig.savefig(OUT, dpi=100)
print("saved", OUT)
