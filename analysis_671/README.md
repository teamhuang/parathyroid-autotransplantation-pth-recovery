# Parathyroid autotransplantation and postoperative parathyroid hormone levels after endoscopic thyroidectomy

Run `python analysis.py /restricted/analytic.csv` in an authorized environment. No participant records are distributed. The script prints aggregate estimates. Tested with numpy 2.3.5, pandas 3.0.1, scipy 1.18.1, scikit-learn 1.9.1 and statsmodels 0.15.0.

## Inputs

Use the 671 eligible adults in the frozen analytic row order. Keep one row per patient and blank numeric cells for missing values. Do not supply direct identifiers. The input requires the following fields.

- autotransplant (1 for PAT, 0 for no PAT), month (operation month in YYYY-MM)
- age in years, female (0/1), tumor_diameter in cm, t_stage_num (1–4), n_stage_num (0, 1, 2 for N0, N1a, N1b), central_ln_dissect (count), central_ln_positive, lateral_neck_dissection, total_thyroidectomy (last three binary)
- pth_preop_val and ca_preop_val for preoperative assays
- pth_pod1, pth_2w, pth_2m, pth_6m in pmol/L and ca_pod1, ca_2w, ca_2m, ca_6m in mmol/L. Use the study's corrected values, including 0.05 for results below 0.1 on day 1.
- Optional matching_ps is the stored average propensity score for the original optimal matching sensitivity analysis. The models refit the scores from baseline and surgical covariates. The stored score is used only to verify agreement and reproduce the original pairing. The second matching run uses the newly estimated scores. Ties or nearly equivalent assignments can change the paired standard error.

## Scope

The script fits five chained imputations, the logistic propensity model, overlap-weighted visit contrasts (PAT mean, control mean, difference, HC1 interval and P value), the exchangeable longitudinal GEE, Holm tests, group-stratified bootstrap intervals, censoring-weighted comparisons, paired comparisons and calendar restrictions. The day 1 difference is approximately −0.330 pmol/L. The aligned joint interaction test gives P = 0.284. The complete first visit block is aligned with the order of patient clusters used to update the working correlation. The exploratory calendar analyses use the full-cohort weights.

Source-record adjudication, data extraction, additional sensitivity analyses and publication graphics are outside this script. Patient-level data and stored matching scores remain restricted.
