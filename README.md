# Parathyroid Autotransplantation and Postoperative PTH Recovery after Endoscopic Thyroidectomy

## Current cohort of 671 adults

See [analysis code and input schema](analysis_671/) for the overlap-weighted analysis. The earlier matching protocol below is archived and does not describe the current cohort.

## Archived matching study


Reproduction code for the manuscript

> **腔镜甲状腺手术中甲状旁腺自体移植对术后甲状旁腺激素恢复轨迹的影响**
> ——一项基于倾向性评分匹配的统一队列研究
>
> Effect of parathyroid autotransplantation on postoperative parathyroid hormone
> recovery trajectories after endoscopic thyroidectomy: a unified-cohort
> propensity-score-matched study

---

## 1. What this repository contains

| Path | Contents |
|---|---|
| `analysis/paths.py` | Cross-platform path resolution (Windows / macOS / Linux) |
| `analysis/12_authoritative_numbers.py` | **Single source of truth** for every statistic quoted in the manuscript. Produces `analysis/authoritative_numbers.json` |
| `analysis/16_renumber_references.py` | Renumbers the reference list by order of first appearance and rewrites in-text citation markers accordingly |
| `analysis/10_create_docx_windows.py` | Builds the submission-ready Word manuscript (SCI-style three-line tables, figures and tables placed after the main text) |
| `analysis/11_verify_manuscript_numbers.py` | **Independent recomputation** of every quoted number from the raw matched cohort, without reusing any intermediate conclusion |
| `analysis/13_validate_final_docx.py` | Post-generation validation of the Word file (structure, section order, figure/table numbering, reference list, numeric consistency, fonts) |
| `analysis/19_replacement_inference.py` | Cluster-aware inference for matching with replacement (cluster bootstrap, CR1 sandwich, two-way clustering) |
| `analysis/20_advanced_inference.py` | GEE with dual clustering, subgroup interaction, robust location, IPCW, PS overlap |
| `analysis/21_review_reinforcement.py` | Post-review recomputation: no-replacement matching order sensitivity, CR1 inference for secondary outcomes, Holm under cluster-robust P, right-censoring of 6-month follow-up, subgroup independent-control counts |
| `analysis/17_create_supplementary.py` | Builds the supplementary-material Word file (12 supplementary three-line tables S1–S12 + supplementary Figure S1 patient flow diagram) |
| `analysis/18_verify_numbering_consistency.py` | Automated numbering audit: reference first-appearance order, table/figure cross-references, supplementary-material cross-references, caption self-containment |
| `analysis/15_verify_references_pubmed.py` | Verifies every reference against PubMed E-utilities (title / journal / year / volume / issue / pages) |
| `analysis/15b_verify_refs_round2.py` | Degraded-field fallback search for references not retrieved by exact-title matching |
| `analysis/15c_verify_refs_round3.py` | Round-3 verification of statistical classics and candidate replacements for unverifiable entries |
| `analysis/legacy/` | Superseded pipeline scripts, retained for provenance only |
| `figures/source/plot_figure1.py` | Nature-style publication-grade figure generation (independent panels + combined figure) |
| `figures/source/quality_check.py` | Automated 48-item quality check of the figure deliverables |
| `figures/panels/` | Independent sub-figures: `panel_A`–`panel_E`, each as 600 dpi PNG + editable vector PDF |
| `figures/combined/` | `Figure_1.pdf` / `Figure_1.png` — combined figure with A–E panel labels |
| `data/` | Placeholder only. **No patient-level data is distributed with this repository** |

---

## 2. Data availability

The source cohort contains direct and indirect patient identifiers (names, exact
surgical dates, tumour dimensions, laboratory values). In accordance with the
Declaration of Helsinki and the approval of the institutional ethics committee,
**no patient-level data file is included in this repository and none can be
released publicly.**

To rerun the pipeline you must obtain the two intermediate datasets from the
corresponding author under a data-sharing agreement:

| File | Description |
|---|---|
| `data/prepared_data.csv` | Analysis-ready cohort before matching (664 eligible patients) |
| `data/matched_final.csv` | Unified matched cohort (472 pairs, 1:1 nearest-neighbour matching with replacement) |

`data/prepared_data.csv` is derived from the institutional electronic medical
record; `data/matched_final.csv` is produced by `analysis/02_ps_matching*.py`
from it.

See `data/README.md` for the full variable dictionary.

---

## 3. Requirements

```
python >= 3.10
numpy      >= 2.0
pandas     >= 2.0
scipy      >= 1.11
matplotlib >= 3.8
scikit-learn >= 1.3
statsmodels >= 0.14
python-docx >= 1.1
lxml
```

Install with:

```bash
pip install -r requirements.txt
```

Arial must be installed for publication-grade figure output. The plotting
script raises an explicit `RuntimeError` if Arial is unavailable rather than
silently substituting another typeface.

---

## 4. Reproduction pipeline

Run from the repository root. Paths are resolved automatically; if you keep the
repository elsewhere, set `THYROID_REPO_ROOT` to the repository root.

```bash
# Step 1 — regenerate every statistic quoted in the manuscript
python analysis/12_authoritative_numbers.py
#    -> analysis/authoritative_numbers.json

# Step 2 — independent cross-check of the same numbers
python analysis/11_verify_manuscript_numbers.py
#    -> analysis/verification_output.json

# Step 3 — robust-inference and post-review recomputation
python analysis/19_replacement_inference.py
python analysis/20_advanced_inference.py
python analysis/21_review_reinforcement.py
#    -> replacement_inference.json / advanced_inference.json / review_reinforcement.json

# Step 4 — Nature-style figures (independent panels + combined figure)
python figures/source/plot_figure1.py
#    -> figures/panels/panel_A..E.{png,pdf}
#    -> figures/combined/Figure_1.{png,pdf}

# Step 5 — automated figure quality check (48 items)
python figures/source/quality_check.py
#    -> figures/_quality_check.json

# Step 6 — build the Word manuscript
python analysis/10_create_docx_windows.py
#    -> 甲状旁腺自体移植_论文_完整版.docx

# Step 7 — build the supplementary-material Word file
python analysis/17_create_supplementary.py
#    -> 甲状旁腺自体移植_论文_补充材料.docx

# Step 8 — validate the generated Word files
python analysis/13_validate_final_docx.py
#    -> structural / numeric / font checks on the main manuscript

# Step 9 — automated numbering audit (references, tables, figures, supplements)
python analysis/18_verify_numbering_consistency.py
#    -> analysis/numbering_audit.json
```

### Reference verification (optional, requires network access)

```bash
python analysis/15_verify_references_pubmed.py    # -> analysis/_refcheck.json
python analysis/15b_verify_refs_round2.py          # -> analysis/_refcheck2.json
python analysis/15c_verify_refs_round3.py          # -> analysis/_refcheck3.json
```

---

## 5. Methodological notes

**Unified matched cohort.** All time points are evaluated in a single matched
cohort of 472 pairs. Earlier pipelines matched independently at each time
point, which produced inconsistent denominators and — because of
position-truncation on missing values — a spurious Holm-corrected significance
for the 2-month and 6-month recovery-rate comparisons. `12_authoritative_numbers.py`
merges strictly on `pair_id` to eliminate this class of error.

**Controls are reused.** Because matching is with replacement, the 472 control
rows correspond to 112 distinct control patients (mean reuse 4.21, maximum 48).
Inference therefore relies on variance estimators that accommodate repeated
use (bootstrap with resampling, weighted standard errors, Wilcoxon signed-rank
tests).

**Units.** All PTH values and differences are reported in pmol/L, the unit used
by the hospital laboratory (reference interval 1.6–9.5 pmol/L). No unit
conversion was applied.

**Estimands.** Cohort flow: 756 raw records → 664 eligible → 659 with a
complete propensity-score covariate set (5 excluded for missing preoperative
calcium) → 472 matched pairs.

**Multiplicity.** The Holm-Bonferroni family comprises 7 tests (4 PTH time
points + 3 recovery-rate time points).

**Subgroup analyses are exploratory** and are not corrected for multiplicity;
they are reported as effect-direction hints rather than confirmatory inference.
The total-thyroidectomy subgroup contains 47 pairs but only 2 independent
controls, so no reliable clustered inference is possible.

**Matching order matters.** Greedy nearest-neighbour matching without
replacement yields 133 pairs when treated patients are traversed in ascending
propensity-score order (the same order as the primary analysis) and 135 pairs
in descending order. The ascending-order result is authoritative; the
descending-order result is reported only as an order-sensitivity observation.

**Six-month follow-up is right-censored.** With the latest recorded surgical
date as the observation endpoint, 344 of 664 eligible patients had not yet
completed a six-month window. Completion among patients whose window was
closed was 58.1% (60.6% transplanted, 45.1% controls), lower than the raw
40.8% would suggest once administrative censoring is removed.

**Secondary outcomes under clustering.** Under CR1 clustering by independent
control, the POD1 recovery-rate difference (−18.4 percentage points) and the
POD1 low-PTH rate difference (+11.4 points) are no longer statistically
significant (P=0.083 and P=0.070), and the corresponding Holm-adjusted P
values are 0.497 and — (not in the 7-test family).

---

## 6. Figure specification

| Item | Value |
|---|---|
| Typeface | Arial (8 pt; panel labels Arial Bold 10 pt) |
| Background | Pure white |
| PNG resolution | 600 dpi |
| PDF | True vector, `pdf.fonttype = 42` (text remains editable) |
| Panel size | 4 × 4 cm starting point, widened where labels require |
| X-axis category labels | 45° rotation, right-aligned, `rotation_mode='anchor'` |
| Panel labels | Added only in the combined figure, never inside an independent panel |
| SVG files | None are produced |

Palette: deep blue `#1F4E79` (autotransplantation), teal `#2E8B8B`
(no autotransplantation), soft orange `#E8A33D` (thresholds), brick red
`#C0504D` (statistically significant), dark grey `#4D4D4D` (non-significant).
Line style and marker shape duplicate the colour encoding for readers with
colour-vision deficiency.

---

## 7. Citation

If you use this code, please cite the corresponding manuscript.

---

## 8. License

Code is released under the MIT License. See `LICENSE`.
