# Data directory

## No patient-level data is distributed with this repository

The source cohort contains direct and indirect patient identifiers — patient
names, exact surgical dates, tumour dimensions and serial laboratory values.
Under the Declaration of Helsinki and the institutional ethics approval, these
data cannot be published openly, and no de-identified subset large enough to
rerun the analysis can be released without a formal data-sharing agreement.

## Required files

To rerun the pipeline, place the following two files in this directory:

### `prepared_data.csv`

Analysis-ready cohort before matching (664 eligible patients).

| Column | Type | Description |
|---|---|---|
| `name` | str | Patient identifier — **remove before any public deposit** |
| `surgery_date` | date | Date of surgery — **remove before any public deposit** |
| `surgery_name` | str | Procedure name |
| `sex` | str | Sex |
| `age` | float | Age (years) |
| `central_ln_dissect` | int | Number of central-compartment lymph nodes dissected |
| `central_ln_metas` | int | Central-compartment nodal metastases |
| `lateral_neck_dissection` | int | Lateral neck dissection performed (0/1) |
| `tumor_diameter` | float | Maximum pathological tumour diameter (cm) |
| `t_stage_num` | int | TNM T stage (ordinal) |
| `n_stage_num` | int | TNM N stage (ordinal) |
| `pth_preop` | float | Preoperative serum PTH (pg/mL) |
| `pth_pod1` | float | Postoperative day-1 PTH (pg/mL) |
| `pth_2w` | float | Postoperative 2-week PTH (pg/mL) |
| `pth_2m` | float | Postoperative 2-month PTH (pg/mL) |
| `pth_6m` | float | Postoperative 6-month PTH (pg/mL) |
| `ca_preop` | float | Preoperative serum calcium (mmol/L) |
| `autotransplant` | int | Parathyroid autotransplantation performed (1 = yes, 0 = no) |
| `total_thyroidectomy` | int | Total thyroidectomy (1 = yes, 0 = no) |
| `pth_preop_val` | float | Preoperative PTH used in the propensity-score model |
| `ca_preop_val` | float | Preoperative calcium used in the propensity-score model |

### `matched_final.csv`

Unified matched cohort (472 pairs = 944 rows). Contains all columns above plus:

| Column | Type | Description |
|---|---|---|
| `pair_id` | int | Matched-pair identifier; the key for strict pairwise alignment |
| `ps_score` | float | Propensity score |
| `ps_decile` | int | Propensity-score decile |
| `match_weight` | float | Matching weight |
| `pth_drop_pod1` | float | POD1 PTH drop from baseline |
| `pth_recovery_2w/2m/6m` | float | PTH recovery ratio at 2 weeks / 2 months / 6 months |
| `hypopara_pod1`, `hypopara_6m` | int | Low-PTH flag at POD1 / 6 months |
| `favorable_recovery` | int | Favourable recovery (recovery ratio ≥ 70%) |

**`matched_final.csv` is produced by `analysis/02_ps_matching.py`** from
`prepared_data.csv`; it does not need to be supplied separately.

## How to obtain them

Contact the corresponding author. Data access is conditional on a signed
data-sharing agreement and on the ethics committee's approval of the specific
request.
