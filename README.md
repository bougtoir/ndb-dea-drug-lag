# Measurement Validity of Routine Utilization Indicators — Japan's Hepatitis C Treatment Transition (NDB Open Data, FY2014–FY2024)

> **UTILIZATION INDICATORS ARE OBSERVATIONS, NOT EXPLANATIONS.**
>
> Routine utilization indicators can be measured precisely while remaining ambiguous as measures of clinical need or programme performance. Japan's hepatitis C treatment transition (FY2014–FY2024) provides a worked national example: mixed regulatory indications limit disease-specific attribution, and even verified disease-specific utilization cannot by itself identify unmet need, access, or programme state. Evaluation therefore requires formal indication-specificity audits and triangulation with independent diagnosis-linked and care-cascade data rather than interpretation of utilization counts in isolation.

## Scope and Measurement-Validity Boundaries

This repository analyses aggregated national drug-dispensing data from Japan's public **NDB Open Data** (Editions 1–11, FY2014–FY2024; `n = 11` annual observations). Every series is classified according to official **Pharmaceuticals and Medical Devices Agency (PMDA)** Japanese regulatory labels rather than clinical reputation:

| Drug Group | Regulatory Indication Specificity (PMDA Japan) | Analytic Role |
|---|---|---|
| **Interferon-free DAAs** (9 products; 7 anchor regimens: daclatasvir + asunaprevir, sofosbuvir, ledipasvir/sofosbuvir, ombitasvir/paritaprevir/ritonavir, elbasvir + grazoprevir, glecaprevir/pibrentasvir, sofosbuvir/velpatasvir) | **HCV-specific** (exclusively approved for HCV infection in Japan) | Primary national utilization series (raw dispensed units and anchor-product course-equivalents) |
| **First-generation HCV protease inhibitors** (telaprevir, simeprevir, vaniprevir) | **HCV-specific (restricted legacy marker)** (exclusively HCV genotype 1 triple therapy with PegIFN + RBV) | Restricted legacy marker (`<threshold` from FY2016 onward) |
| **Peginterferon alfa-2a** (Pegasys) | **Mixed-indication** (chronic HCV **and** chronic active HBV, approved Sept 2011) | Qualified legacy comparator; **excluded** from HCV-specific totals and treatment-share denominators |
| **Peginterferon alfa-2b** (Pegintron) | **Mixed-indication** (chronic HCV **and** adjuvant Stage III malignant melanoma, approved May 2015) | Qualified legacy comparator; **excluded** from HCV-specific totals and treatment-share denominators |
| **Conventional interferons** (IFN alfa / beta) | **Mixed-indication** (HBV, HCV, renal cell carcinoma, CML, melanoma, etc.) | Non-HCV-specific background comparator |
| **Ribavirin** (Copegus, Rebetol) | **HCV-specific by disease, but regimen-mixed** (co-administered with both IFN-based and IFN-free SOF/SOF-VEL regimens) | Supplementary sensitivity series only |

### Explicit Non-Identifiability Statements
- **No diagnosis-linked data**: NDB Open Data provides aggregated product-level dispensing without patient identifiers, ICD diagnoses, laboratory results, or cure/completion records.
- **Not a unique patient count**: Dispensed quantities and anchor-product course-equivalents are duration-normalized utilization estimates, **not** observed counts of unique treated patients.
- **No direct disease-burden estimate**: Dispensing volume cannot estimate national HCV prevalence, incidence, or the size of the undiagnosed population.
- **No direct untreated-need or access estimate**: Utilization curves alone cannot measure residual untreated need, financial/geographic access barriers, or linkage-to-care gaps.
- **No causal identification of warehousing or programme phase**: Neither the FY2014–FY2015 surge nor the FY2015–FY2024 post-peak decline uniquely identifies pent-up demand, prevalent-pool depletion, programme saturation, or programme failure without independent triangulating data.
- **Excluded invalid composites**: Combined HCV treatment-course totals (`DAA + PegIFN`) and exact IFN-free HCV treatment shares (`DAA / [DAA + PegIFN]`) are excluded from primary measurement-validity inference because mixed-indication peginterferon contaminates the denominator (HBV-indicated peginterferon alfa-2a rose from **51.2%** of published peginterferon dispensing in FY2014 to **89.1%** in FY2016 and **100.0%** in FY2019–FY2024).

## Verified Headline Findings (`results/jecp_summary.json`)
- **HCV-specific DAA raw dispensing**: rose from **6,736,616** tablets/capsules (FY2014) to a peak of **19,374,861** (FY2015, `+187.6%`), then declined **−94.0%** to **1,164,534** (FY2024). Post-peak descriptive segmented log-linear trend: **−23.8%/yr** (bootstrap 95% CI **−27.5% to −19.9%**, **P < 0.001**; NDB censoring upper bound **−22.2%/yr**, **P < 0.001**).
- **HCV-specific DAA estimated course-equivalents** (anchor products only; **not** unique patients): rose from **13,404** (FY2014) to **89,858** (FY2015, `+570.4%`), then declined **−91.3%** to **7,862** (FY2024); cumulative **305,499** baseline (**270,939** longer-duration sensitivity). Post-peak trend: **−23.3%/yr** (bootstrap 95% CI **−25.9% to −20.7%**, **P < 0.001**; upper bound **−21.6%/yr**, **P < 0.001**).
- **Mixed-indication peginterferon decomposition**: aggregate syringes fell **−99.3%** (619,333 in FY2014 to 4,240 in FY2024; **−33.8%/yr**, 95% CI −41.5% to −25.1%, **P < 0.001**). Peginterferon alfa-2a declined **−30.1%/yr** (95% CI −36.5% to −23.1%, **P < 0.001**; FY2014–FY2024) while alfa-2b declined **−76.6%/yr** (95% CI −83.7% to −66.5%, **P < 0.001**; FY2014–FY2018, below threshold FY2019+), raising alfa-2a's share to **100.0%** from FY2019 onward.
- **NDB publication-threshold censoring**: across **417** target rows, **113** cells were suppressed (`<1,000`) and **293** unpublished product-sheet-years were bounded deterministically. Maximum potentially hidden DAA volume in FY2024 was **1.7%**.

## Data Source
- **NDB Open Data** (Editions 1–11, FY2014–FY2024): Ministry of Health, Labour and Welfare (Japan), `https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/0000177182.html`
- **Official Japanese Drug Labels**: Pharmaceuticals and Medical Devices Agency (PMDA), `https://www.pmda.go.jp/PmdaSearch/iyakuSearch/`

## Reproduce
```bash
# 1. Core canonical dataset & baseline scripts
python3 scripts/download_ndb.py        # fetch raw NDB workbooks into data/ndb_raw/
python3 scripts/build_dataset.py       # build canonical CSVs + NDB censoring upper bounds
python3 scripts/analyze.py             # -> results/summary.json
python3 scripts/course_estimate.py     # -> results/course_estimate.json
python3 scripts/its_analysis.py        # -> results/its_summary.json

# 2. Measurement-validity evaluation pipeline (primary current analysis)
python3 scripts/jecp_analysis.py       # -> results/jecp_summary.json
python3 scripts/make_jecp_figures.py   # -> 500 dpi TIFF, 300 dpi PNG, editable PPTX
```
*(Manuscript DOCX and submission ZIP generation scripts are kept in the private authoring repository and excluded from the public code/data mirror.)*

## Public Repository
All analysis scripts, derived datasets, and reproducible figure/manuscript generators are openly available at **https://github.com/bougtoir/ndb-dea-drug-lag**.
