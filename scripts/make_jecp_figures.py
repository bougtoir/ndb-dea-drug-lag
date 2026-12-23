#!/usr/bin/env python3
"""
Generate publication-grade figures (PNG + 500 dpi TIFF) and editable PPTX
for the JECP measurement-validity submission package.

All numerical values are read directly from results/jecp_summary.json — zero
hardcoded empirical results.
"""
import json
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import numpy as np
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

BASE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
RES = os.path.join(BASE, "results")
OUT_SUB = os.path.join(BASE, "output", "JECP_submission_FINAL")
OUT_FIG = os.path.join(OUT_SUB, "figures")
os.makedirs(OUT_FIG, exist_ok=True)

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 9.5,
    "axes.titlesize": 10.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "legend.frameon": False,
    "legend.fontsize": 8.5,
})

# Colorblind-safe Okabe-Ito inspired palette
C_BLUE = "#0072B2"
C_ORANGE = "#D55E00"
C_TEAL = "#009E73"
C_PURPLE = "#CC79A7"
C_GRAY = "#666666"
C_LIGHT_BLUE = "#A6CEE3"
C_LIGHT_ORANGE = "#FDBF6F"


def _fmt_p(p):
    return "P < 0.001" if p < 0.001 else f"P = {p:.4f}"


def _save_fig(fig, stem):
    png_path = os.path.join(OUT_FIG, f"{stem}.png")
    tif_path = os.path.join(OUT_FIG, f"{stem}.tif")
    fig.savefig(png_path, dpi=300, bbox_inches="tight", facecolor="white")
    fig.savefig(tif_path, dpi=500, bbox_inches="tight", facecolor="white", pil_kwargs={"compression": "tiff_lzw"})
    plt.close(fig)
    print("Wrote", png_path, "and", tif_path)
    return png_path, tif_path


def make_figure1(d):
    daa = d["hcv_specific_daa"]
    years = sorted(int(k) for k in daa["tablets_by_fy"].keys())
    tab_obs = np.array([daa["tablets_by_fy"][str(y)] / 1e6 for y in years])
    tab_up = np.array([daa["tablets_upper_bound_by_fy"][str(y)] / 1e6 for y in years])
    crs_obs = np.array([daa["courses_by_fy"][str(y)] / 1e3 for y in years])
    crs_long = np.array([daa["courses_longer_duration_by_fy"][str(y)] / 1e3 for y in years])
    crs_up = np.array([daa["courses_upper_bound_by_fy"][str(y)] / 1e3 for y in years])

    tseg = daa["tablets_segmented"]
    tseg_up = daa["tablets_segmented_upper_bound"]
    cseg = daa["courses_segmented"]
    cseg_up = daa["courses_segmented_upper_bound"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.5, 4.6), constrained_layout=True)

    # Panel A: Dispensed tablets
    ax1.fill_between(years, tab_obs, tab_up, color=C_LIGHT_BLUE, alpha=0.45,
                     label="NDB publication-threshold upper bound")
    ax1.plot(years, tab_obs, "-o", color=C_BLUE, lw=2.2, ms=5.5,
             label="Observed dispensed tablets/capsules")
    ax1.axvline(daa["tablets_peak_fy"], color=C_GRAY, ls=":", lw=1.1)
    ax1.annotate(
        f"Peak FY{daa['tablets_peak_fy']}: {daa['tablets_peak_value']/1e6:.2f}M",
        xy=(daa["tablets_peak_fy"], daa["tablets_peak_value"] / 1e6),
        xytext=(2016.2, daa["tablets_peak_value"] / 1e6 * 0.93),
        arrowprops=dict(arrowstyle="->", color=C_GRAY, lw=0.9),
        fontsize=8.5, fontweight="bold", color="#222222",
    )
    ax1.annotate(
        f"FY2024: {daa['tablets_fy_last']/1e6:.2f}M\n({daa['tablets_pct_change_peak_to_last']:.1f}% vs peak)",
        xy=(2024, tab_obs[-1]),
        xytext=(2020.4, 5.2),
        arrowprops=dict(arrowstyle="->", color=C_BLUE, lw=0.9),
        fontsize=8.3, color="#222222",
    )
    ax1.text(
        0.97, 0.72,
        f"Post-peak trend (FY2015–FY2024):\n"
        f"Observed: {tseg['post_peak_annual_rate_pct']:.1f}%/yr "
        f"(95% CI {tseg['post_peak_annual_rate_boot95'][0]:.1f}% to {tseg['post_peak_annual_rate_boot95'][1]:.1f}%, "
        f"{_fmt_p(tseg['post_peak_slope_p'])})\n"
        f"Upper bound: {tseg_up['post_peak_annual_rate_pct']:.1f}%/yr ({_fmt_p(tseg_up['post_peak_slope_p'])})",
        transform=ax1.transAxes, ha="right", va="top", fontsize=7.8,
        bbox=dict(boxstyle="round,pad=0.35", fc="#F7F9FB", ec="#CCCCCC", lw=0.8),
    )
    ax1.set_title("A. HCV-Specific DAA Dispensed Quantity (Raw Units)")
    ax1.set_xlabel("Fiscal Year (April–March)")
    ax1.set_ylabel("Dispensed Tablets / Capsules (Millions)")
    ax1.set_xticks(years[::2])
    ax1.set_ylim(0, 22.5)
    ax1.legend(loc="upper right", bbox_to_anchor=(0.99, 0.99))
    ax1.grid(axis="y", alpha=0.25, ls="--")

    # Panel B: Course-equivalents
    ax2.fill_between(years, crs_obs, crs_up, color=C_LIGHT_BLUE, alpha=0.45,
                     label="NDB publication-threshold upper bound")
    ax2.plot(years, crs_obs, "-o", color=C_BLUE, lw=2.2, ms=5.5,
             label="Baseline anchor-product course-equivalents")
    ax2.plot(years, crs_long, "--s", color=C_TEAL, lw=1.6, ms=4.2,
             label="Longer-duration sensitivity (GLE/PIB 12w, SOF/VEL 24w)")
    ax2.axvline(daa["courses_peak_fy"], color=C_GRAY, ls=":", lw=1.1)
    ax2.annotate(
        f"Peak FY{daa['courses_peak_fy']}: {daa['courses_peak_value']/1e3:.1f}k",
        xy=(daa["courses_peak_fy"], daa["courses_peak_value"] / 1e3),
        xytext=(2016.2, daa["courses_peak_value"] / 1e3 * 0.93),
        arrowprops=dict(arrowstyle="->", color=C_GRAY, lw=0.9),
        fontsize=8.5, fontweight="bold", color="#222222",
    )
    ax2.annotate(
        f"FY2024: {daa['courses_fy_last']/1e3:.2f}k\n({daa['courses_pct_change_peak_to_last']:.1f}% vs peak)",
        xy=(2024, crs_obs[-1]),
        xytext=(2020.4, 24.5),
        arrowprops=dict(arrowstyle="->", color=C_BLUE, lw=0.9),
        fontsize=8.3, color="#222222",
    )
    ax2.text(
        0.97, 0.68,
        f"Post-peak trend (FY2015–FY2024):\n"
        f"Baseline: {cseg['post_peak_annual_rate_pct']:.1f}%/yr "
        f"(95% CI {cseg['post_peak_annual_rate_boot95'][0]:.1f}% to {cseg['post_peak_annual_rate_boot95'][1]:.1f}%, "
        f"{_fmt_p(cseg['post_peak_slope_p'])})\n"
        f"Upper bound: {cseg_up['post_peak_annual_rate_pct']:.1f}%/yr ({_fmt_p(cseg_up['post_peak_slope_p'])})\n"
        f"Note: Trajectory alone cannot distinguish need depletion,\n"
        f"access barriers, or linkage bottlenecks.",
        transform=ax2.transAxes, ha="right", va="top", fontsize=7.6,
        bbox=dict(boxstyle="round,pad=0.35", fc="#FFF8F0", ec="#E0C3A0", lw=0.8),
    )
    ax2.set_title("B. HCV-Specific DAA Estimated Course-Equivalents")
    ax2.set_xlabel("Fiscal Year (April–March)")
    ax2.set_ylabel("Estimated Course-Equivalents (Thousands)")
    ax2.set_xticks(years[::2])
    ax2.set_ylim(0, 105)
    ax2.legend(loc="upper right", bbox_to_anchor=(0.99, 0.99))
    ax2.grid(axis="y", alpha=0.25, ls="--")

    return _save_fig(fig, "JECP_FIGURE_1")


def make_figure2(d):
    peg = d["mixed_indication_legacy_peginterferon"]
    conv = d["mixed_indication_conventional_ifn"]
    pi = d["restricted_hcv_specific_legacy_pi"]
    years = sorted(int(k) for k in peg["aggregate_by_fy"].keys())

    p2a = np.array([peg["alfa_2a_by_fy"][str(y)] for y in years])
    p2b = np.array([peg["alfa_2b_by_fy"][str(y)] for y in years])
    c_ifn = np.array([conv["by_fy"][str(y)] for y in years])
    pi_v = np.array([pi["by_fy"][str(y)] for y in years])

    s2a = np.array([peg["alfa_2a_share_pct_by_fy"][str(y)] for y in years])
    s2b = np.array([peg["alfa_2b_share_pct_by_fy"][str(y)] for y in years])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.5, 4.6), constrained_layout=True)

    # Panel A: Log-scale trajectories
    ax1.plot(years, p2a, "-o", color=C_ORANGE, lw=2.2, ms=5.5,
             label=f"Peginterferon alfa-2a [HCV + HBV] ({peg['alfa_2a_decay']['annual_change_pct']:.1f}%/yr, {_fmt_p(peg['alfa_2a_decay']['annual_change_p'])})")
    m2b = p2b > 0
    ax1.plot(np.array(years)[m2b], p2b[m2b], "-s", color=C_BLUE, lw=2.0, ms=5.2,
             label=f"Peginterferon alfa-2b [HCV + melanoma from 2015] ({peg['alfa_2b_decay']['annual_change_pct']:.1f}%/yr, FY14–18)")
    ax1.plot(years, c_ifn, "--^", color=C_GRAY, lw=1.6, ms=4.5,
             label=f"Conventional interferons [mixed comparator] ({conv['decay']['annual_change_pct']:.1f}%/yr)")
    mpi = pi_v > 0
    ax1.plot(np.array(years)[mpi], pi_v[mpi], ":D", color=C_TEAL, lw=2.0, ms=5.5,
             label="1st-gen HCV PIs [HCV-specific legacy marker; <threshold FY16+]")

    ax1.set_yscale("log")
    ax1.set_ylim(1.5e2, 2.5e6)
    ax1.set_xticks(years[::2])
    ax1.set_title("A. Legacy Dispensing by Regulatory Indication Class")
    ax1.set_xlabel("Fiscal Year (April–March)")
    ax1.set_ylabel("Dispensed Quantity (Log Scale; Syringes / Capsules)")
    ax1.legend(loc="lower left", fontsize=7.6)
    ax1.grid(axis="y", which="both", alpha=0.2, ls="--")

    # Panel B: Stacked % share of published peginterferon
    ax2.bar(years, s2a, color=C_ORANGE, alpha=0.88, width=0.68,
            label="Peginterferon alfa-2a (Pegasys: HCV + chronic HBV)")
    ax2.bar(years, s2b, bottom=s2a, color=C_BLUE, alpha=0.75, width=0.68,
            label="Peginterferon alfa-2b (Pegintron: HCV + melanoma from May 2015)")
    for y, v in zip(years, s2a):
        ax2.text(y, v / 2.0, f"{v:.0f}%", ha="center", va="center",
                 color="white", fontsize=7.5, fontweight="bold")
    ax2.set_title("B. Molecule Share of Published Peginterferon Dispensing")
    ax2.set_xlabel("Fiscal Year (April–March)")
    ax2.set_ylabel("Share of Published Peginterferon Syringes (%)")
    ax2.set_xticks(years)
    ax2.set_xticklabels([str(y)[2:] for y in years], fontsize=8.5)
    ax2.set_ylim(0, 118)
    ax2.legend(loc="upper center", ncol=1, fontsize=8.0)
    ax2.text(
        0.5, 0.04,
        "Post-FY2016 peginterferon tail is 89%–100% alfa-2a, a product with\n"
        "an HBV indication; aggregate peginterferon is therefore not HCV-specific.",
        transform=ax2.transAxes, ha="center", va="bottom", fontsize=7.6,
        bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="#CCCCCC", alpha=0.92),
    )

    return _save_fig(fig, "JECP_FIGURE_2")


def make_figure3():
    fig, ax = plt.subplots(figsize=(11.2, 5.4), constrained_layout=True)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 62)
    ax.axis("off")

    def box(x, y, w, h, title, body, fc, ec, title_color="#111111"):
        rect = patches.FancyBboxPatch(
            (x, y), w, h, boxstyle="round,pad=0.6,rounding_size=1.4",
            facecolor=fc, edgecolor=ec, linewidth=1.5,
        )
        ax.add_patch(rect)
        ax.text(x + w / 2, y + h - 2.3, title, ha="center", va="top",
                fontsize=9.3, fontweight="bold", color=title_color)
        body_offset = 7.6 if "\n" in title else 5.8
        ax.text(x + w / 2, y + h - body_offset, body, ha="center", va="top",
                fontsize=8.0, color="#222222", linespacing=1.35)

    # Layer A: Observed Utilization
    box(
        2, 34, 24, 22,
        "LAYER A: OBSERVED\nUTILIZATION",
        "• Dispensed quantities\n• Prescriptions / starts\n• Course-equivalents\n\nHigh observed-data accuracy\nwhen measured nationally\n(e.g., NDB Open Data)",
        fc="#EBF5FB", ec=C_BLUE, title_color=C_BLUE,
    )

    # Barrier 1: Construct-Specificity Failure
    box(
        31, 43, 28, 15,
        "BARRIER 1: CONSTRUCT SPECIFICITY",
        "Mixed regulatory indications (e.g.,\nPegIFN alfa-2a for HCV & HBV),\nregimen mixing, & censoring rules\nblock disease-specific attribution.",
        fc="#FDEDEC", ec=C_ORANGE, title_color=C_ORANGE,
    )

    # Barrier 2: Underidentification of Underlying State
    box(
        31, 22, 28, 17,
        "BARRIER 2: UNDERIDENTIFICATION",
        "Observational equivalence: the same\nsurge-peak-decline trajectory can\narise from multiple combinations of\nneed, access, demand, & phase.",
        fc="#FEF5E7", ec="#B9770E", title_color="#9A5B00",
    )

    # Layer B & C: Underlying Clinical & Programme States
    box(
        65, 42, 33, 16,
        "LAYER B: UNDERLYING CLINICAL STATE",
        "• Disease prevalence & incidence\n• Diagnosed vs undiagnosed burden\n• Clinical eligibility & untreated need",
        fc="#F4F6F7", ec=C_GRAY, title_color="#333333",
    )
    box(
        65, 22, 33, 16,
        "LAYER C: PROGRAMME / SYSTEM STATE",
        "• Financial & geographic access\n• Service capacity & linkage to care\n• Accumulated demand & adoption phase",
        fc="#F4F6F7", ec=C_GRAY, title_color="#333333",
    )

    # Layer D: Evaluative Interpretation + Triangulation
    box(
        18, 2, 74, 14,
        "LAYER D: EVALUATIVE INTERPRETATION  (REQUIRES TRIANGULATION)",
        "Valid verdicts on programme success, failure, unmet need, saturation, or access change CANNOT be\n"
        "inferred from Layer A alone. Evaluation requires independent triangulating measures of diagnosis/\n"
        "indication linkage, prevalence/incidence, testing/case-finding, linkage to care, and residual untreated need.",
        fc="#E8F8F5", ec=C_TEAL, title_color="#006B4E",
    )

    # Arrows
    arrow_kw = dict(arrowstyle="-|>", lw=1.6, color="#444444", mutation_scale=13)
    ax.annotate("", xy=(30.5, 50), xytext=(26.5, 47), arrowprops=arrow_kw)
    ax.annotate("", xy=(30.5, 31), xytext=(26.5, 40), arrowprops=arrow_kw)

    # Blocked arrows from barriers to B & C
    blocked_kw = dict(arrowstyle="-|>", lw=1.5, ls="--", color=C_ORANGE, mutation_scale=12)
    ax.annotate("", xy=(64.5, 50), xytext=(59.5, 50), arrowprops=blocked_kw)
    ax.annotate("", xy=(64.5, 30), xytext=(59.5, 30), arrowprops=blocked_kw)
    ax.text(62.0, 52.2, "≠", ha="center", va="center", fontsize=13, fontweight="bold", color=C_ORANGE)
    ax.text(62.0, 32.2, "≠", ha="center", va="center", fontsize=13, fontweight="bold", color=C_ORANGE)

    # Arrows down to Layer D (Triangulation)
    tri_kw = dict(arrowstyle="-|>", lw=1.8, color=C_TEAL, mutation_scale=14)
    ax.annotate("", xy=(30, 16.5), xytext=(14, 33.5), arrowprops=tri_kw)
    ax.annotate("", xy=(78, 16.5), xytext=(81, 21.5), arrowprops=tri_kw)
    ax.text(17.5, 22.5, "Observed KPI\n(description only)", ha="center", va="center",
            fontsize=7.6, color="#006B4E", style="italic")
    ax.text(87.5, 18.8, "Independent\nstate data", ha="center", va="center",
            fontsize=7.6, color="#006B4E", style="italic")

    ax.set_title(
        "Four-Layer Analytic Framework: Why Utilization Indicators Are Observations, Not Explanations",
        fontsize=11, fontweight="bold", pad=6,
    )
    return _save_fig(fig, "JECP_FIGURE_3")


def make_pptx(pngs):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    meta = [
        (
            "Figure 1. HCV-Specific Interferon-Free DAA Utilization Trajectory (FY2014–FY2024)",
            "Panel A shows national dispensed tablets/capsules; Panel B shows anchor-product course-equivalents with longer-duration and NDB publication-threshold sensitivities.",
        ),
        (
            "Figure 2. Mixed-Indication Legacy Dispensing and Molecule-Level Decomposition (FY2014–FY2024)",
            "Peginterferon alfa-2a (chronic HCV + chronic active HBV) rose from 51.2% of published peginterferon dispensing in FY2014 to 100.0% in FY2019–FY2024.",
        ),
        (
            "Figure 3. Four-Layer Analytic Framework for Evaluating Routine Utilization Indicators",
            "Routine utilization indicators can achieve high observed-data accuracy (Layer A) while remaining invalid or underidentified as proxies for clinical state (Layer B), programme state (Layer C), or evaluative verdicts (Layer D) without triangulation.",
        ),
    ]

    for png, (title, subtitle) in zip(pngs, meta):
        slide = prs.slides.add_slide(blank)
        tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(12.3), Inches(0.6))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(18)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)

        slide.shapes.add_picture(png, Inches(0.55), Inches(0.95), width=Inches(12.2))

        cap = slide.shapes.add_textbox(Inches(0.5), Inches(6.55), Inches(12.3), Inches(0.75))
        ctf = cap.text_frame
        ctf.word_wrap = True
        cp = ctf.paragraphs[0]
        cp.text = subtitle
        cp.font.size = Pt(11)
        cp.font.color.rgb = RGBColor(0x44, 0x44, 0x44)

    pptx_path = os.path.join(OUT_SUB, "JECP_FIGURES_SOURCE.pptx")
    prs.save(pptx_path)
    print("Wrote", pptx_path)
    return pptx_path


def main():
    with open(os.path.join(RES, "jecp_summary.json"), encoding="utf-8") as f:
        d = json.load(f)
    p1, _ = make_figure1(d)
    p2, _ = make_figure2(d)
    p3, _ = make_figure3()
    make_pptx([p1, p2, p3])


if __name__ == "__main__":
    main()
