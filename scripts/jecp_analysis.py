#!/usr/bin/env python3
"""
JECP measurement-validity analysis module for the Japan NDB Open Data
hepatitis C treatment transition worked example (FY2014-FY2024).

Produces results/jecp_summary.json directly from canonical data/ files and
existing analysis functions without modifying or overwriting any prior
journal variants.

Key measurement-validity rules enforced here:
  1. Primary HCV-specific empirical series: interferon-free DAA dispensing
     (tablets/capsules) and anchor-product course-equivalent estimates, where
     every included product has exclusively HCV regulatory indications in Japan.
  2. Mixed-indication legacy series: peginterferon dispensing (syringes) is
     explicitly decomposed into peginterferon alfa-2a (Pegasys: chronic HCV +
     chronic active HBV since Sept 2011) and peginterferon alfa-2b (Pegintron:
     chronic HCV + adjuvant Stage III malignant melanoma since May 2015), and
     is NOT converted into HCV-specific patient or treatment counts.
  3. Removed invalid constructs: combined HCV treatment-course totals and
     exact IFN-free HCV treatment-share percentages are NOT reported as valid
     diagnosis-specific estimates because mixed-indication peginterferon enters
     their denominator.
  4. Retained modeled effects report point estimate, 95% CI (HAC and residual
     bootstrap, 10,000 resamples), and exact P value.
"""
import json
import os
import sys

import numpy as np
import pandas as pd

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

import course_estimate
import its_analysis

BASE = os.path.join(SCRIPT_DIR, "..")
DATA = os.path.join(BASE, "data")
RES = os.path.join(BASE, "results")
os.makedirs(RES, exist_ok=True)


def _reset_rng():
    """Ensure deterministic bootstrap intervals identical across standalone runs."""
    its_analysis.RNG = np.random.default_rng(20240722)


def main(verbose=True):
    # Canonical inputs
    ts = pd.read_csv(os.path.join(DATA, "hcv_timeseries.csv")).set_index("fy")
    ts_up = pd.read_csv(os.path.join(DATA, "hcv_timeseries_upper.csv")).set_index("fy")
    prod = pd.read_csv(os.path.join(DATA, "hcv_product_timeseries.csv"))
    prod_up = pd.read_csv(os.path.join(DATA, "hcv_product_timeseries_upper.csv"))
    raw = pd.read_csv(os.path.join(DATA, "target_drugs_long.csv"))

    with open(os.path.join(RES, "summary.json"), encoding="utf-8") as f:
        canon_summary = json.load(f)
    with open(os.path.join(RES, "course_estimate.json"), encoding="utf-8") as f:
        canon_ce = json.load(f)
    with open(os.path.join(RES, "its_summary.json"), encoding="utf-8") as f:
        canon_its = json.load(f)

    year_cols = [c for c in prod.columns if c not in ("group", "product")]
    years = [int(c) for c in year_cols]

    # 1. HCV-specific interferon-free DAA series (tablets & course-equivalents)
    daa_tablets = prod[prod["group"] == "DAA"][year_cols].sum(axis=0)
    daa_tablets.index = years
    daa_tablets_up = prod_up[prod_up["group"] == "DAA"][year_cols].sum(axis=0)
    daa_tablets_up.index = years

    daa_courses = pd.Series(
        {int(k): float(v) for k, v in canon_ce["estimated_courses_by_fy"].items()}
    ).sort_index()
    daa_courses_long = pd.Series(
        {int(k): float(v) for k, v in canon_ce["estimated_courses_by_fy_longer_duration"].items()}
    ).sort_index()
    daa_courses_up = pd.Series(
        {int(k): float(v) for k, v in canon_ce["censoring_upper_bound"]["daa_estimated_courses_by_fy"].items()}
    ).sort_index()

    # Segmented models on HCV-specific DAA course-equivalents (same HAC + 10k bootstrap)
    _reset_rng()
    daa_courses_seg = its_analysis.segmented_daa(daa_courses)
    _reset_rng()
    daa_courses_long_seg = its_analysis.segmented_daa(daa_courses_long)
    _reset_rng()
    daa_courses_up_seg = its_analysis.segmented_daa(daa_courses_up)

    # 2. Mixed-indication peginterferon molecule-level decomposition
    peg = raw[raw["group"] == "IFN_peg"].copy()
    peg["molecule"] = peg["drug_name"].apply(
        lambda s: "peginterferon_alfa_2a" if "ペガシス" in str(s) else "peginterferon_alfa_2b"
    )
    piv = (
        peg.pivot_table(index="fy", columns="molecule", values="total_qty", aggfunc="sum", fill_value=0.0)
        .reindex(years, fill_value=0.0)
    )
    piv["total"] = piv["peginterferon_alfa_2a"] + piv["peginterferon_alfa_2b"]
    piv["alfa_2a_share_pct"] = np.where(
        piv["total"] > 0, piv["peginterferon_alfa_2a"] / piv["total"] * 100.0, np.nan
    )
    piv["alfa_2b_share_pct"] = np.where(
        piv["total"] > 0, piv["peginterferon_alfa_2b"] / piv["total"] * 100.0, np.nan
    )

    _reset_rng()
    peg_2a_decay = its_analysis.exp_decay(piv["peginterferon_alfa_2a"], "peginterferon_alfa_2a")
    _reset_rng()
    peg_2b_decay = its_analysis.exp_decay(piv["peginterferon_alfa_2b"], "peginterferon_alfa_2b")

    # 3. Restricted HCV-specific legacy markers: first-generation NS3/4A PIs
    pi_rows = prod[prod["group"] == "PI_ifn"].set_index("product")[year_cols]
    pi_total = pi_rows.sum(axis=0)
    pi_total.index = years
    pi_up_total = prod_up[prod_up["group"] == "PI_ifn"][year_cols].sum(axis=0)
    pi_up_total.index = years

    # 4. Per-product DAA peak and cumulative dispensed quantities / courses
    daa_per_product = {}
    for p, pinfo in canon_ce["per_product"].items():
        c_by_fy = {int(k): round(float(v), 1) for k, v in pinfo["courses_by_fy"].items()}
        t_row = prod[(prod["group"] == "DAA") & (prod["product"] == p)][year_cols].iloc[0]
        t_by_fy = {int(c): round(float(t_row[c]), 1) for c in year_cols}
        daa_per_product[p] = {
            "is_anchor": bool(pinfo["is_anchor"]),
            "units_per_course": float(pinfo["units_per_course"]),
            "cumulative_tablets": round(sum(t_by_fy.values()), 1),
            "cumulative_courses": round(sum(c_by_fy.values()), 1),
            "tablets_by_fy": t_by_fy,
            "courses_by_fy": c_by_fy,
        }

    # Verify DAA tablets segmented matches canonical its_summary.json
    daa_tab_peak_fy = int(daa_tablets.idxmax())
    daa_crs_peak_fy = int(daa_courses.idxmax())

    out = {
        "study_design": (
            "Descriptive national utilization and measurement-validity evaluation using "
            "Japan NDB Open Data editions 1-11 (FY2014-FY2024; n=11 annual observations). "
            "Aggregate diagnosis-unlinked dispensing data; not unique patient counts."
        ),
        "fiscal_year_range": [int(min(years)), int(max(years))],
        "n_fiscal_years": len(years),
        "n_target_rows": int(canon_summary["censoring"]["n_target_rows"]),
        "n_suppressed_target_cells": int(canon_summary["censoring"]["n_suppressed_target_cells"]),
        "n_unpublished_product_sheet_years_bounded": int(
            canon_summary["censoring"]["n_unpublished_product_sheet_years_bounded"]
        ),
        "hcv_specific_daa": {
            "indication_status": "HCV-specific (all 9 interferon-free DAA products carry exclusively HCV indications in Japan)",
            "n_products": 9,
            "n_anchor_regimens": 7,
            "tablets_by_fy": {int(y): round(float(daa_tablets.loc[y]), 1) for y in years},
            "tablets_upper_bound_by_fy": {int(y): round(float(daa_tablets_up.loc[y]), 1) for y in years},
            "tablets_fy_first": round(float(daa_tablets.iloc[0]), 1),
            "tablets_peak_fy": daa_tab_peak_fy,
            "tablets_peak_value": round(float(daa_tablets.loc[daa_tab_peak_fy]), 1),
            "tablets_fy_last": round(float(daa_tablets.iloc[-1]), 1),
            "tablets_pct_change_first_to_peak": round(float(canon_summary["daa_total"]["pct_change_first_to_peak"]), 1),
            "tablets_pct_change_peak_to_last": round(float(canon_summary["daa_total"]["pct_change_peak_to_last"]), 1),
            "tablets_upper_bound_fy_last": round(float(daa_tablets_up.iloc[-1]), 1),
            "tablets_upper_bound_pct_change_peak_to_last": round(
                float(canon_summary["daa_total_upper_bound"]["pct_change_peak_to_last"]), 1
            ),
            "tablets_pct_hidden_max_overall": round(
                float(canon_summary["censoring"]["daa_total_pct_hidden_max_overall"]), 1
            ),
            "tablets_pct_hidden_max_fy2024": round(
                float(canon_summary["censoring"]["daa_total_pct_hidden_max_by_fy"]["2024"]), 1
            ),
            "courses_by_fy": {int(y): round(float(daa_courses.loc[y]), 1) for y in years},
            "courses_longer_duration_by_fy": {int(y): round(float(daa_courses_long.loc[y]), 1) for y in years},
            "courses_upper_bound_by_fy": {int(y): round(float(daa_courses_up.loc[y]), 1) for y in years},
            "courses_fy_first": round(float(daa_courses.iloc[0]), 1),
            "courses_peak_fy": daa_crs_peak_fy,
            "courses_peak_value": round(float(daa_courses.loc[daa_crs_peak_fy]), 1),
            "courses_fy_last": round(float(daa_courses.iloc[-1]), 1),
            "courses_upper_bound_fy_last": round(float(daa_courses_up.iloc[-1]), 1),
            "courses_pct_change_first_to_peak": round(
                (float(daa_courses.loc[daa_crs_peak_fy]) - float(daa_courses.iloc[0]))
                / float(daa_courses.iloc[0]) * 100.0,
                1,
            ),
            "courses_pct_change_peak_to_last": round(
                (float(daa_courses.iloc[-1]) - float(daa_courses.loc[daa_crs_peak_fy]))
                / float(daa_courses.loc[daa_crs_peak_fy]) * 100.0,
                1,
            ),
            "courses_upper_bound_pct_change_peak_to_last": round(
                (float(daa_courses_up.iloc[-1]) - float(daa_courses_up.loc[daa_crs_peak_fy]))
                / float(daa_courses_up.loc[daa_crs_peak_fy]) * 100.0,
                1,
            ),
            "courses_cumulative": round(float(canon_ce["estimated_total_courses"]), 1),
            "courses_cumulative_longer_duration": round(float(canon_ce["estimated_total_courses_range"][0]), 1),
            "courses_cumulative_upper_bound": round(float(daa_courses_up.sum()), 1),
            "tablets_segmented": canon_its["daa_segmented"],
            "tablets_segmented_upper_bound": canon_its["censoring_upper_bound"]["daa_segmented"],
            "courses_segmented": daa_courses_seg,
            "courses_segmented_longer_duration": daa_courses_long_seg,
            "courses_segmented_upper_bound": daa_courses_up_seg,
            "per_product": daa_per_product,
        },
        "mixed_indication_legacy_peginterferon": {
            "indication_status": (
                "Mixed-indication (NOT HCV-specific): peginterferon alfa-2a (Pegasys) carries "
                "both chronic HCV and chronic active HBV indications in Japan (HBV approved Sept 2011); "
                "peginterferon alfa-2b (Pegintron) carried chronic HCV/compensated cirrhosis indications "
                "and gained adjuvant Stage III malignant melanoma approval in May 2015."
            ),
            "aggregate_by_fy": {int(y): round(float(piv.loc[y, "total"]), 1) for y in years},
            "aggregate_upper_bound_by_fy": {int(y): round(float(ts_up.loc[y, "IFN_peg"]), 1) for y in years},
            "alfa_2a_by_fy": {int(y): round(float(piv.loc[y, "peginterferon_alfa_2a"]), 1) for y in years},
            "alfa_2b_by_fy": {int(y): round(float(piv.loc[y, "peginterferon_alfa_2b"]), 1) for y in years},
            "alfa_2a_share_pct_by_fy": {int(y): round(float(piv.loc[y, "alfa_2a_share_pct"]), 1) for y in years},
            "alfa_2b_share_pct_by_fy": {int(y): round(float(piv.loc[y, "alfa_2b_share_pct"]), 1) for y in years},
            "cumulative_total": round(float(piv["total"].sum()), 1),
            "cumulative_alfa_2a": round(float(piv["peginterferon_alfa_2a"].sum()), 1),
            "cumulative_alfa_2b": round(float(piv["peginterferon_alfa_2b"].sum()), 1),
            "cumulative_alfa_2a_share_pct": round(
                float(piv["peginterferon_alfa_2a"].sum() / piv["total"].sum() * 100.0), 1
            ),
            "aggregate_fy_first": round(float(piv.loc[years[0], "total"]), 1),
            "aggregate_fy_last": round(float(piv.loc[years[-1], "total"]), 1),
            "aggregate_pct_change_first_to_last": round(
                float(canon_summary["peginterferon"]["pct_change_first_to_last"]), 1
            ),
            "alfa_2a_pct_change_first_to_last": round(
                (float(piv.loc[years[-1], "peginterferon_alfa_2a"]) - float(piv.loc[years[0], "peginterferon_alfa_2a"]))
                / float(piv.loc[years[0], "peginterferon_alfa_2a"]) * 100.0,
                1,
            ),
            "aggregate_decay": canon_its["peginterferon_decay"],
            "aggregate_decay_upper_bound": canon_its["censoring_upper_bound"]["peginterferon_decay"],
            "alfa_2a_decay": peg_2a_decay,
            "alfa_2b_decay": peg_2b_decay,
        },
        "mixed_indication_conventional_ifn": {
            "indication_status": "Mixed-indication (non-HCV-specific comparator: HBV, HCV, renal cell carcinoma, CML, melanoma, etc.)",
            "by_fy": {int(y): round(float(ts.loc[y, "IFN_conv"]), 1) for y in years},
            "fy_first": round(float(ts.loc[years[0], "IFN_conv"]), 1),
            "fy_last": round(float(ts.loc[years[-1], "IFN_conv"]), 1),
            "pct_change_first_to_last": round(float(canon_summary["interferon_conventional"]["pct_change_first_to_last"]), 1),
            "decay": canon_its["conventional_ifn_decay"],
        },
        "restricted_hcv_specific_legacy_pi": {
            "indication_status": (
                "HCV-specific restricted legacy marker (telaprevir, simeprevir, vaniprevir): "
                "exclusively approved for chronic HCV genotype 1 in combination with peginterferon + ribavirin."
            ),
            "by_fy": {int(y): round(float(pi_total.loc[y]), 1) for y in years},
            "upper_bound_by_fy": {int(y): round(float(pi_up_total.loc[y]), 1) for y in years},
            "fy_first": round(float(pi_total.loc[years[0]]), 1),
            "fy_2015": round(float(pi_total.loc[2015]), 1),
            "first_year_below_threshold": int(
                canon_summary["protease_inhibitors_with_interferon"]["first_year_below_publication_threshold"]
            ),
            "upper_bound_fy_last": round(float(pi_up_total.loc[years[-1]]), 1),
        },
        "regimen_mixed_ribavirin": {
            "indication_status": (
                "HCV-specific by regulatory indication (Copegus, Rebetol), but regimen-mixed across "
                "interferon-based therapy and interferon-free sofosbuvir + ribavirin (and later SOF/VEL + RBV)."
            ),
            "by_fy": {int(y): round(float(ts.loc[y, "ribavirin"]), 1) for y in years},
            "upper_bound_by_fy": {int(y): round(float(ts_up.loc[y, "ribavirin"]), 1) for y in years},
            "fy_first": round(float(ts.loc[years[0], "ribavirin"]), 1),
            "fy_last": round(float(ts.loc[years[-1], "ribavirin"]), 1),
            "pct_change_first_to_last": round(float(canon_summary["ribavirin"]["pct_change_first_to_last"]), 1),
            "decay": canon_its["ribavirin_decay"],
            "rebound_within_censoring_bound": bool(canon_summary["ribavirin"]["rebound_within_censoring_bound"]),
            "reappeared_fy": int(canon_summary["ribavirin"]["reappeared_fy"]),
        },
        "removed_invalid_constructs": [
            "Combined HCV treatment-course volume (FY2014 26,307 -> FY2015 92,589 -> FY2024 7,950): removed from primary results because mixed-indication peginterferon entered the sum.",
            "Exact IFN-free HCV treatment share (50.9% -> 97.0%): removed from primary results because denominator included mixed-indication peginterferon.",
            "Combined-volume segmented regression (-23.4%/yr, slope change -1.26): replaced by HCV-specific DAA course-equivalent and tablet segmented regressions.",
            "HCV-specific peginterferon wording: removed; peginterferon is classified as mixed-indication legacy dispensing.",
        ],
    }

    out_path = os.path.join(RES, "jecp_summary.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
    if verbose:
        print("Wrote", out_path)
        print("DAA courses segmented:", json.dumps(daa_courses_seg, indent=2))
        print("DAA courses upper bound segmented:", json.dumps(daa_courses_up_seg, indent=2))
        print("PegIFN alfa-2a decay:", json.dumps(peg_2a_decay, indent=2))
        print("PegIFN alfa-2b decay:", json.dumps(peg_2b_decay, indent=2))
    return out


if __name__ == "__main__":
    main()
