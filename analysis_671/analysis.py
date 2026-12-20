"""Overlap weighting and postoperative laboratory outcomes in 671 adults."""

import argparse
from scipy.stats import wilcoxon
import pandas as pd
import numpy as np
import statsmodels.api as sm
from sklearn.linear_model import LogisticRegression
from scipy.optimize import linear_sum_assignment
from scipy.stats import t as student, ttest_1samp
from statsmodels.stats.multitest import multipletests

SEED = 20261213
COVARIATES = [
    "age",
    "female",
    "tumor_diameter",
    "t_stage_num",
    "n_stage_num",
    "central_ln_dissect",
    "central_ln_positive",
    "lateral_neck_dissection",
    "total_thyroidectomy",
    "pth_preop_val",
    "ca_preop_val",
]
CONT_VARS = [
    "age",
    "tumor_diameter",
    "t_stage_num",
    "n_stage_num",
    "central_ln_dissect",
    "pth_preop_val",
    "ca_preop_val",
]
BIN_VARS = [
    "female",
    "central_ln_positive",
    "lateral_neck_dissection",
    "total_thyroidectomy",
]


def mice_impute(df: pd.DataFrame, cols: list[str], m: int = 5, seed: int = SEED):
    """Simple chained-equation imputation for the PS covariates.

    Continuous: linear prediction plus a resampled residual; binary: logistic draw.
    Returns list of m completed DataFrames (only the covariate columns).
    """
    rng = np.random.default_rng(seed)
    X = df[cols].astype(float).copy()
    out = []
    for _ in range(m):
        Xi = X.copy()
        # initialize missing with observed random draws
        for c in cols:
            miss = Xi[c].isna()
            if miss.any():
                Xi.loc[miss, c] = rng.choice(X[c].dropna().values, size=int(miss.sum()))
        # iterate chained equations
        for _it in range(10):
            for c in cols:
                miss = X[c].isna()
                if not miss.any():
                    continue
                obs = ~miss
                y = Xi.loc[obs, c]
                Xo = Xi.loc[obs, [k for k in cols if k != c]]
                Xm = Xi.loc[miss, [k for k in cols if k != c]]
                if c in BIN_VARS or set(X[c].dropna().unique()) <= {0, 1}:
                    from sklearn.linear_model import LogisticRegression as LR

                    mod = LR(max_iter=2000, C=1.0)
                    mod.fit(Xo, y)
                    p = mod.predict_proba(Xm)[:, 1]
                    Xi.loc[miss, c] = (rng.random(len(p)) < p).astype(float)
                else:
                    from sklearn.linear_model import LinearRegression as LRn

                    mod = LRn()
                    mod.fit(Xo, y)
                    pred = mod.predict(Xm)
                    resid = y - mod.predict(Xo)
                    Xi.loc[miss, c] = pred + rng.choice(
                        resid, size=len(pred), replace=True
                    )
        out.append(Xi.copy())
    return out


def run(path):
    fields = (
        COVARIATES
        + ["autotransplant", "month", "matching_ps"]
        + [k + "_" + t for t in ["pod1", "2w", "2m", "6m"] for k in ["pth", "ca"]]
    )
    elig = pd.read_csv(path, usecols=fields)
    assert len(elig) == 671 and elig.pth_pod1.notna().all() and elig.age.min() >= 18
    assert elig.month.str.fullmatch(r"20[0-9]{2}-[01][0-9]").all()
    assert elig.autotransplant.value_counts().to_dict() == {1: 537, 0: 134}
    A = elig["autotransplant"].astype(int).values

    # --- multiple imputation of covariates ---------------------------------
    imp_list = mice_impute(elig, COVARIATES, m=5)
    print(
        f"covariate missingness before imputation: "
        f"{int(elig[COVARIATES].isna().any(axis=1).sum())} patients affected"
    )

    ps_list, w_ow_list = [], []

    for Xi in imp_list:
        # standardize continuous covariates inside each imputation
        Xs = Xi.copy()
        for c in CONT_VARS:
            sd = Xs[c].std(ddof=0)
            Xs[c] = (Xs[c] - Xs[c].mean()) / (sd if sd and sd > 0 else 1.0)
        lr = LogisticRegression(max_iter=5000, C=np.inf, solver="lbfgs")
        lr.fit(Xs.values, A)
        ps = lr.predict_proba(Xs.values)[:, 1]
        ps = np.clip(ps, 1e-6, 1 - 1e-6)
        ps_list.append(ps)
        w_ow_list.append(np.where(A == 1, 1 - ps, ps))

    d = elig.copy()
    d["patient_id"] = np.arange(len(d))
    d["ps"] = np.mean(ps_list, axis=0)
    d["w_ow"] = np.mean(w_ow_list, axis=0)
    tests = []
    for g, z in d.groupby("autotransplant"):
        print("PAT", g, len(z), "ESS", z.w_ow.sum() ** 2 / (z.w_ow**2).sum())
    L = []
    for t in ["pod1", "2w", "2m", "6m"]:
        z = d.dropna(subset=["pth_" + t]).copy()
        z["visit"] = t
        z["y"] = z["pth_" + t]
        L.append(z)
        for k in ["pth", "ca", "low", "normal"]:
            v = z.copy()
            if k == "ca":
                v = d.dropna(subset=["ca_" + t]).copy()
                v["y"] = v["ca_" + t]
            if k == "low":
                v["y"] = (v.y < 1.6).astype(float)
            if k == "normal":
                v["y"] = v.y.between(1.6, 9.5).astype(float)
            m = sm.WLS(v.y, sm.add_constant(v.autotransplant), weights=v.w_ow).fit(
                cov_type="HC1"
            )
            if t in ("pod1", "6m") and k == "low":
                tests.append(m.pvalues.iloc[1])
            print(
                t,
                k,
                len(v),
                *(
                    round(a, 6)
                    for a in [
                        m.params.sum(),
                        m.params.iloc[0],
                        m.params.iloc[1],
                        *m.conf_int().iloc[1],
                        m.pvalues.iloc[1],
                    ]
                ),
            )
    z = pd.concat(L, ignore_index=True)
    X = pd.DataFrame({"intercept": 1, "PAT": z.autotransplant})
    for k in ["2w", "2m", "6m"]:
        X[k] = (z.visit == k).astype(float)
    X["baseline"] = (z.pth_preop_val - z.pth_preop_val.mean()) / np.std(z.pth_preop_val)
    for k in ["2w", "2m", "6m"]:
        X["int" + k] = X.PAT * X[k]
    # Visit-major input puts one complete POD1 block first. Align that block
    # with sorted GEE cluster labels for exchangeable correlation updates.
    assert np.array_equal(z.patient_id.iloc[:len(d)], np.arange(len(d)))
    assert z.groupby("patient_id").w_ow.nunique().eq(1).all()
    m = sm.GEE(
        z.y,
        X,
        groups=z.patient_id,
        weights=z.w_ow,
        cov_struct=sm.cov_struct.Exchangeable(),
    ).fit()
    print(
        len(z),
        np.std(z.pth_preop_val),
        m.params,
        m.wald_test(np.eye(9)[-3:], scalar=True),
    )

    tests.append(m.wald_test(np.eye(9)[-3:], scalar=True).pvalue)
    print("Holm (day 1, 6 months, interaction)", multipletests(tests, method="holm")[1])
    print(
        "GEE",
        m.params.tolist(),
        m.bse.tolist(),
        m.conf_int().values.tolist(),
        m.pvalues.tolist(),
    )
    for j, k in enumerate(["pod1", "2w", "2m", "6m"]):
        v = np.eye(9)[1].copy()
        if j:
            v[j + 5] = 1
        result = m.t_test(v)
        selected = z.visit == k
        design = X.loc[selected].copy()
        means = []
        for group in (1, 0):
            design["PAT"] = group
            for suffix in ["2w", "2m", "6m"]:
                design["int" + suffix] = group * design[suffix]
            means.append(
                float(np.average(m.predict(design), weights=z.loc[selected, "w_ow"]))
            )
        print(
            "visit",
            k,
            [
                *means,
                float(result.effect.item()),
                float(result.sd.item()),
                *result.conf_int()[0].tolist(),
                float(result.pvalue.item()),
            ],
        )
    assert np.max(np.abs(d.ps - d.matching_ps)) < 1e-6
    print("Largest absolute PS discrepancy", np.max(np.abs(d.ps-d.matching_ps)))
    for score in [d.matching_ps, d.ps]:
        print("Matching on",score.name)
        match(d, score)

    for end in ["2025-06", "2025-08", "2025-09", "2025-12"]:
        h = d[d.month <= end]
        v = h.dropna(subset=["pth_6m"])
        m = sm.WLS(v.pth_6m, sm.add_constant(v.autotransplant), weights=v.w_ow).fit(
            cov_type="HC1"
        )
        print(
            end,
            len(h),
            len(v),
            h.groupby("autotransplant").pth_6m.agg(["size", "count"]),
            m.params.tolist(),
            m.conf_int().iloc[1].tolist(),
            m.pvalues.iloc[1],
        )
    print(d.groupby("month").pth_6m.agg(["size", "count"]))


def match(d, score):
    l = np.log(score / (1 - score)).to_numpy()
    i = np.flatnonzero(d.autotransplant == 1)
    j = np.flatnonzero(d.autotransplant == 0)
    C = abs(l[i, None] - l[j])
    r, c = linear_sum_assignment(np.where(C <= 0.2 * l.std(), C, 1e6))
    assert (C[r, c] <= 0.2 * l.std()).all()
    diff = d.pth_pod1.to_numpy()[i[r]] - d.pth_pod1.to_numpy()[j[c]]
    print(
        "paired",
        wilcoxon(diff),
        ttest_1samp(diff, 0),
        len(diff),
        C[r, c].max(),
        student.interval(
            0.95,
            len(diff) - 1,
            loc=diff.mean(),
            scale=diff.std(ddof=1) / len(diff) ** 0.5,
        ),
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "csv", help="Restricted analytic file with one row per participant"
    )
    run(parser.parse_args().csv)
