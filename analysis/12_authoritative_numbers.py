"""
权威数值基准生成器 (Authoritative Numbers)
=========================================
本脚本是本手稿所有正文的**唯一数值真源**。

设计原则（针对此前发现的多管线不一致问题）：
1. 采用**统一匹配队列**（unified matched cohort）：472 对，所有时间点共用同一匹配。
2. 所有配对比较一律按 `pair_id` **严格对齐**（merge on pair_id），
   杜绝 `dropna()` + 位置截断导致的错位配对。
3. 匹配前基线以 PS 建模可分析集（659 例）为准，匹配后以 472 对为准。
4. 输出 `authoritative_numbers.json`，手稿正文数值全部取自该文件。

生成日期：2026-11-28
"""
import pandas as pd
import numpy as np
from scipy import stats
import json
import os
import warnings

warnings.filterwarnings('ignore')

BASE = 'F:/甲状腺 龙进/另一篇/analysis'
OUT = os.path.join(BASE, 'authoritative_numbers.json')

PS_COV = ['age', 'female', 'tumor_diameter', 't_stage_num', 'n_stage_num',
          'central_ln_dissect', 'central_ln_positive', 'lateral_neck_dissection',
          'total_thyroidectomy', 'pth_preop_val', 'ca_preop_val']

TP = {'POD1': 'pth_pod1', '2W': 'pth_2w', '2M': 'pth_2m', '6M': 'pth_6m'}
R = {}

# ============================================================
# 0. 队列口径
# ============================================================
df = pd.read_csv(os.path.join(BASE, 'prepared_data.csv'))
mf = pd.read_csv(os.path.join(BASE, 'matched_final.csv'))

df_eligible = df.dropna(subset=['pth_preop', 'pth_pod1']).copy()
df_ps = df_eligible.dropna(subset=PS_COV).copy()

R['cohort'] = dict(
    raw_rows=int(len(df)),
    eligible_rows=int(len(df_eligible)),
    eligible_treated=int((df_eligible['autotransplant'] == 1).sum()),
    eligible_control=int((df_eligible['autotransplant'] == 0).sum()),
    ps_analytic_rows=int(len(df_ps)),
    ps_analytic_treated=int((df_ps['autotransplant'] == 1).sum()),
    ps_analytic_control=int((df_ps['autotransplant'] == 0).sum()),
    excluded_missing_covariate=int(len(df_eligible) - len(df_ps)),
    missing_covariate_var='ca_preop_val',
    matched_pairs=int(len(mf) / 2),
    control_individuals=int(mf[mf['autotransplant'] == 0]['姓名'].nunique()),
    control_rows=int((mf['autotransplant'] == 0).sum()),
    max_reuse=int(mf[mf['autotransplant'] == 0]['姓名'].value_counts().max()),
)

t_all = mf[mf['autotransplant'] == 1]
c_all = mf[mf['autotransplant'] == 0]
R['cohort']['mean_reuse'] = R['cohort']['control_rows'] / R['cohort']['control_individuals']
R['cohort']['n_reused_controls'] = int(
    (c_all['姓名'].value_counts() > 1).sum())

# ============================================================
# 1. 基线特征表（匹配前 659 vs 匹配后 472 对）
# ============================================================
def smd_continuous(x1, x0):
    """标准化均数差（Hedges 无修正版，Austin 2009）"""
    n1, n0 = len(x1), len(x0)
    if n1 < 2 or n0 < 2:
        return np.nan
    pooled = np.sqrt(((n1 - 1) * x1.var(ddof=1) + (n0 - 1) * x0.var(ddof=1)) / (n1 + n0 - 2))
    if pooled == 0:
        return 0.0
    return (x1.mean() - x0.mean()) / pooled


def smd_binary(p1, p0):
    """二元变量 SMD = (p1-p0)/sqrt((p1(1-p1)+p0(1-p0))/2)"""
    denom = np.sqrt((p1 * (1 - p1) + p0 * (1 - p0)) / 2)
    if denom == 0:
        return 0.0
    return (p1 - p0) / denom


def fmt_continuous(vals):
    return f"{vals.mean():.2f}±{vals.std(ddof=1):.2f}"


def fmt_binary(flags, n):
    k = int(flags.sum())
    return f"{k}/{n} ({k / n * 100:.1f}%)"


before_t = df_ps[df_ps['autotransplant'] == 1]
before_c = df_ps[df_ps['autotransplant'] == 0]

# 匹配后：按 pair_id 对齐后的队列（仅完整配对者纳入平衡诊断）
def aligned_pairs(col=None):
    """按 pair_id 严格对齐配对；始终携带 pth_preop 以便计算恢复率。"""
    t = t_all[['pair_id', 'pth_preop']].copy()
    c = c_all[['pair_id', 'pth_preop']].copy()
    if col:
        t = t_all[['pair_id', 'pth_preop', col]].dropna(subset=[col])
        c = c_all[['pair_id', 'pth_preop', col]].dropna(subset=[col])
    m = t.merge(c, on='pair_id', suffixes=('_t', '_c'))
    return m


after_m = aligned_pairs()
R['baseline'] = []
BASELINE_SPEC = [
    ('年龄（岁）', 'age', 'cont'),
    ('女性', 'female', 'bin'),
    ('肿瘤直径（cm）', 'tumor_diameter', 'cont'),
    ('T分期', 't_stage_num', 'cont'),
    ('N分期', 'n_stage_num', 'cont'),
    ('中央区淋巴结清扫数', 'central_ln_dissect', 'cont'),
    ('中央区淋巴结转移', 'central_ln_positive', 'bin'),
    ('侧颈淋巴结清扫', 'lateral_neck_dissection', 'bin'),
    ('全甲状腺切除', 'total_thyroidectomy', 'bin'),
    ('术前PTH（pmol/L）', 'pth_preop_val', 'cont'),
    ('术前血钙（mmol/L）', 'ca_preop_val', 'cont'),
]

for label, var, kind in BASELINE_SPEC:
    if kind == 'cont':
        b_t = before_t[var].dropna()
        b_c = before_c[var].dropna()
        a_t = after_m[f'{var}_t'] if f'{var}_t' in after_m.columns else None
        a_c = after_m[f'{var}_c'] if f'{var}_c' in after_m.columns else None
        if a_t is None:
            a_t = t_all[var].dropna()
            a_c = c_all[var].dropna()
        row = dict(
            label=label, var=var,
            before_t=fmt_continuous(b_t), before_c=fmt_continuous(b_c),
            smd_before=round(smd_continuous(b_t.values, b_c.values), 3),
            after_t=fmt_continuous(a_t), after_c=fmt_continuous(a_c),
            smd_after=round(smd_continuous(a_t.values, a_c.values), 3),
        )
    else:
        b_t = (before_t[var] > 0.5)
        b_c = (before_c[var] > 0.5)
        a_t = (after_m[f'{var}_t'] > 0.5) if f'{var}_t' in after_m.columns else (t_all[var] > 0.5)
        a_c = (after_m[f'{var}_c'] > 0.5) if f'{var}_c' in after_m.columns else (c_all[var] > 0.5)
        row = dict(
            label=label, var=var,
            before_t=fmt_binary(b_t, len(b_t)), before_c=fmt_binary(b_c, len(b_c)),
            smd_before=round(smd_binary(b_t.mean(), b_c.mean()), 3),
            after_t=fmt_binary(a_t, len(a_t)), after_c=fmt_binary(a_c, len(a_c)),
            smd_after=round(smd_binary(a_t.mean(), a_c.mean()), 3),
        )
    R['baseline'].append(row)

R['baseline_summary'] = dict(
    max_smd_before=round(max(abs(r['smd_before']) for r in R['baseline']), 3),
    max_smd_after=round(max(abs(r['smd_after']) for r in R['baseline']), 3),
    n_smd_lt_01_after=sum(1 for r in R['baseline'] if abs(r['smd_after']) < 0.1),
)

# ============================================================
# 2. PTH 水平：各时间点配对比较（pair_id 严格对齐）
# ============================================================
def bootstrap_ci(diff, n_boot=2000, seed=42):
    rng = np.random.default_rng(seed)
    boots = np.array([rng.choice(diff, len(diff), replace=True).mean() for _ in range(n_boot)])
    lo, hi = np.percentile(boots, [2.5, 97.5])
    p = 2 * min(np.mean(boots >= 0), np.mean(boots <= 0))
    return lo, hi, float(p)


R['pth'] = {}
for label, col in TP.items():
    m = aligned_pairs(col)
    m = m.dropna(subset=['pth_preop_t', 'pth_preop_c'])
    diff = (m[f'{col}_t'] - m[f'{col}_c']).values
    n = len(diff)
    lo, hi, p_boot = bootstrap_ci(diff)
    sw_p = float(stats.shapiro(diff)[1])
    w_p = float(stats.wilcoxon(diff)[1])
    sd_diff = diff.std(ddof=1)
    R['pth'][label] = dict(
        n=n,
        mean_t=round(m[f'{col}_t'].mean(), 4), sd_t=round(m[f'{col}_t'].std(ddof=1), 4),
        mean_c=round(m[f'{col}_c'].mean(), 4), sd_c=round(m[f'{col}_c'].std(ddof=1), 4),
        mean_diff=round(diff.mean(), 4), ci_lo=round(lo, 4), ci_hi=round(hi, 4),
        p_boot=round(p_boot, 4), p_wilcoxon=round(w_p, 4), shapiro_p=sw_p,
        cohens_d=round(diff.mean() / sd_diff, 3),
        sd_t_display=f"{m[f'{col}_t'].mean():.2f}±{m[f'{col}_t'].std(ddof=1):.2f}",
        sd_c_display=f"{m[f'{col}_c'].mean():.2f}±{m[f'{col}_c'].std(ddof=1):.2f}",
    )

# ============================================================
# 3. PTH 恢复率（连续）
# ============================================================
R['recovery_ratio'] = {}
for label, col in [('POD1', 'pth_pod1'), ('2M', 'pth_2m'), ('6M', 'pth_6m')]:
    m = aligned_pairs(col).dropna(subset=['pth_preop_t', 'pth_preop_c'])
    rt = (m[f'{col}_t'] / m['pth_preop_t'] * 100).values
    rc = (m[f'{col}_c'] / m['pth_preop_c'] * 100).values
    diff = rt - rc
    lo, hi, p_boot = bootstrap_ci(diff)
    R['recovery_ratio'][label] = dict(
        n=len(diff),
        mean_t=round(rt.mean(), 2), mean_c=round(rc.mean(), 2),
        mean_diff=round(diff.mean(), 2), ci_lo=round(lo, 2), ci_hi=round(hi, 2),
        p_boot=round(p_boot, 4), p_wilcoxon=round(float(stats.wilcoxon(diff)[1]), 4),
        cohens_d=round(diff.mean() / diff.std(ddof=1), 3),
    )

# ============================================================
# 4. 二分类结局：McNemar 精确检验
# ============================================================
def mcnemar_block(col, thresh, direction='low'):
    m = aligned_pairs(col).dropna(subset=['pth_preop_t', 'pth_preop_c'])
    if direction == 'low':
        ft = m[f'{col}_t'] < thresh
        fc = m[f'{col}_c'] < thresh
    else:
        ft = (m[f'{col}_t'] / m['pth_preop_t'] * 100) >= thresh
        fc = (m[f'{col}_c'] / m['pth_preop_c'] * 100) >= thresh
    b = int((ft & ~fc).sum())
    c = int((~ft & fc).sum())
    n = len(m)
    p_exact = float(stats.binomtest(b, b + c, 0.5).pvalue) if (b + c) > 0 else 1.0
    diff = ft.values.astype(float) - fc.values.astype(float)
    lo, hi, p_boot = bootstrap_ci(diff)
    return dict(
        n=n, n_t=int(ft.sum()), n_c=int(fc.sum()),
        pct_t=round(ft.mean() * 100, 1), pct_c=round(fc.mean() * 100, 1),
        b=b, c=c, p_mcnemar_exact=round(p_exact, 4), p_boot=round(p_boot, 4),
        ci_lo=round(lo * 100, 1), ci_hi=round(hi * 100, 1),
        display_t=f"{int(ft.sum())}/{n} ({ft.mean()*100:.1f}%)",
        display_c=f"{int(fc.sum())}/{n} ({fc.mean()*100:.1f}%)",
    )


R['good_recovery'] = {}
R['low_pth'] = {}
for label, col in [('POD1', 'pth_pod1'), ('2M', 'pth_2m'), ('6M', 'pth_6m')]:
    R['good_recovery'][label] = mcnemar_block(col, 70, direction='good')
    R['low_pth'][label] = mcnemar_block(col, 1.6, direction='low')

# ============================================================
# 5. Holm-Bonferroni 校正（主要比较家族 = 4 PTH + 3 恢复率）
# ============================================================
family = [(f'PTH {k}', v['p_boot']) for k, v in R['pth'].items()]
family += [(f'恢复率 {k}', v['p_boot']) for k, v in R['recovery_ratio'].items()]
family.sort(key=lambda x: x[1])
n_fam = len(family)
adj = {}
prev = 0.0
for i, (nm, p) in enumerate(family):
    a = min(1.0, (n_fam - i) * p)
    a = max(a, prev)
    prev = a
    adj[nm] = round(a, 4)
R['holm'] = adj
R['holm_family'] = [f[0] for f in family]

# ============================================================
# 亚组定义与配对提取（供第 6 节的方法一致性检查与第 8 节亚组分析共用）
# ============================================================
def subgroup_pairs(extra_cols, filt=None):
    cols = ['pair_id', 'pth_preop', 'pth_pod1', 'pth_2m', 'pth_6m'] + extra_cols
    tt = t_all[cols].dropna(subset=['pth_pod1'])
    cc = c_all[cols].dropna(subset=['pth_pod1'])
    m = tt.merge(cc, on='pair_id', suffixes=('_t', '_c'))
    if filt is not None:
        m = m.loc[filt(m)]
    return m


SUBGROUPS = [
    ('lobectomy_only', '单侧甲状腺切除', ['total_thyroidectomy'],
     lambda m: m['total_thyroidectomy_t'] == 0),
    ('central_nodes_ge10', '中央区淋巴结清扫≥10枚', ['central_ln_dissect'],
     lambda m: m['central_ln_dissect_t'] >= 10),
]

# ============================================================
# 6. 6M 极端值敏感性分析
# ============================================================
m6 = aligned_pairs('pth_6m').dropna(subset=['pth_preop_t', 'pth_preop_c'])
outlier_mask = m6['pth_6m_t'] > 20
m6_ex = m6[~outlier_mask]
d_ex = (m6_ex['pth_6m_t'] - m6_ex['pth_6m_c']).values
lo_ex, hi_ex, p_ex = bootstrap_ci(d_ex)
R['sensitivity_6m_outlier'] = dict(
    outlier_identified=True,
    outlier_value=float(m6.loc[outlier_mask, 'pth_6m_t'].iloc[0]),
    outlier_preop=float(m6.loc[outlier_mask, 'pth_preop_t'].iloc[0]),
    n_with=int(len(m6)), n_without=int(len(m6_ex)),
    mean_t_ex=round(m6_ex['pth_6m_t'].mean(), 3),
    sd_t_ex=round(m6_ex['pth_6m_t'].std(ddof=1), 3),
    mean_c_ex=round(m6_ex['pth_6m_c'].mean(), 3),
    sd_c_ex=round(m6_ex['pth_6m_c'].std(ddof=1), 3),
    diff_ex=round(d_ex.mean(), 4), ci_lo_ex=round(lo_ex, 4), ci_hi_ex=round(hi_ex, 4),
    p_ex=round(p_ex, 4),
)

# ---- 6M 时点三方法并列（含极端值 vs 剔除极端值）----
# 动机：重算发现 6M 时点 Bootstrap 与 Wilcoxon 结论相反，
# 需完整记录三方法结果与差异成因，供正文与补充表引用。
def three_methods(d):
    """对配对差值同时给出 Bootstrap / Wilcoxon / 配对 t 检验结果。"""
    if len(d) < 3:
        return None
    lo, hi, p_b = bootstrap_ci(d)
    p_w = float(stats.wilcoxon(d)[1])
    p_t = float(stats.ttest_1samp(d, 0.0).pvalue)
    n_pos = int((d > 0).sum())
    n_neg = int((d < 0).sum())
    n_zero = int((d == 0).sum())
    p_sign = (float(stats.binomtest(n_pos, n_pos + n_neg, 0.5).pvalue)
              if (n_pos + n_neg) > 0 else 1.0)
    return dict(
        n=int(len(d)),
        mean_diff=round(d.mean(), 4),
        ci_lo=round(lo, 4), ci_hi=round(hi, 4),
        p_boot=round(p_b, 4), p_wilcoxon=round(p_w, 4), p_ttest=round(p_t, 4),
        p_sign=round(p_sign, 4),
        n_positive=n_pos, n_negative=n_neg, n_zero=n_zero,
        median_diff=round(float(np.median(d)), 4),
        conclusions_agree=bool((p_b < 0.05) == (p_w < 0.05) == (p_t < 0.05)),
    )


d6 = (m6['pth_6m_t'] - m6['pth_6m_c']).values
d6_ex = (m6_ex['pth_6m_t'] - m6_ex['pth_6m_c']).values
R['sensitivity_6m_outlier']['three_methods_with_outlier'] = three_methods(d6)
R['sensitivity_6m_outlier']['three_methods_excluding_outlier'] = three_methods(d6_ex)
R['sensitivity_6m_outlier']['mean_t_with'] = round(m6['pth_6m_t'].mean(), 3)
R['sensitivity_6m_outlier']['sd_t_with'] = round(m6['pth_6m_t'].std(ddof=1), 3)
R['sensitivity_6m_outlier']['mean_c_with'] = round(m6['pth_6m_c'].mean(), 3)
R['sensitivity_6m_outlier']['sd_c_with'] = round(m6['pth_6m_c'].std(ddof=1), 3)
# 剔除极端值后移植组的标准差（即"由X膨胀至Y"中的 X）
R['sensitivity_6m_outlier']['sd_t_without'] = round(m6_ex['pth_6m_t'].std(ddof=1), 3)

# ---- 逐时点方法一致性登记（供正文"结论一致/不一致"表述有据可依）----
R['method_agreement'] = {}
for label, col in TP.items():
    m = aligned_pairs(col).dropna(subset=['pth_preop_t', 'pth_preop_c'])
    d = (m[f'{col}_t'] - m[f'{col}_c']).values
    tm = three_methods(d)
    if tm:
        R['method_agreement'][label] = tm

# ---- 亚组三方法一致性 ----
R['subgroup_method_agreement'] = {}
for key, label, extra, filt in SUBGROUPS:
    m = subgroup_pairs(extra, filt)
    entry = {}
    for tp, col in [('POD1', 'pth_pod1'), ('2M', 'pth_2m'), ('6M', 'pth_6m')]:
        mm = m.dropna(subset=[col + '_t', col + '_c'])
        d = (mm[col + '_t'] - mm[col + '_c']).values
        tm = three_methods(d)
        if tm:
            entry[tp] = tm
    R['subgroup_method_agreement'][key] = entry

# ============================================================
# 7. E-value（VanderWeele & Ding 2017，连续结局近似）
# ============================================================
d_pod1 = abs(R['pth']['POD1']['cohens_d'])
RR_approx = float(np.exp(d_pod1 / 2))
e_value = float(RR_approx + np.sqrt(RR_approx * (RR_approx - 1)))
R['e_value'] = dict(
    cohens_d=round(d_pod1, 4), rr_approx=round(RR_approx, 4), e_value=round(e_value, 3),
    note='连续结局以 Cohen d 经 exp(|d|/2) 近似相对危险度后计算 E-value',
)

# ============================================================
# 8. 亚组分析（探索性；统一匹配队列内按 pair_id 严格对齐）
#    说明：此前手稿中的亚组数字来自旧管线硬编码常量，
#    与统一匹配队列口径不一致；此处统一重算。
# ============================================================
R['subgroup'] = {}
for key, label, extra, filt in SUBGROUPS:
    m = subgroup_pairs(extra, filt)
    entry = {'label': label, 'n_pairs': int(len(m))}
    for tp, col in [('POD1', 'pth_pod1'), ('2M', 'pth_2m'), ('6M', 'pth_6m')]:
        mm = m.dropna(subset=[col + '_t', col + '_c'])
        d = (mm[col + '_t'] - mm[col + '_c']).values
        if len(d) < 5:
            continue
        lo, hi, p_b = bootstrap_ci(d)
        entry[tp] = dict(
            n=int(len(d)),
            mean_t=round(mm[col + '_t'].mean(), 4),
            mean_c=round(mm[col + '_c'].mean(), 4),
            mean_diff=round(d.mean(), 4),
            ci_lo=round(lo, 4), ci_hi=round(hi, 4),
            p_boot=round(p_b, 4),
            p_wilcoxon=round(float(stats.wilcoxon(d)[1]), 4),
            cohens_d=round(d.mean() / d.std(ddof=1), 3),
        )
    # 6M 恢复率
    mm6 = m.dropna(subset=['pth_6m_t', 'pth_6m_c', 'pth_preop_t', 'pth_preop_c'])
    if len(mm6) >= 5:
        rt = (mm6['pth_6m_t'] / mm6['pth_preop_t'] * 100).values
        rc = (mm6['pth_6m_c'] / mm6['pth_preop_c'] * 100).values
        d = rt - rc
        lo, hi, p_b = bootstrap_ci(d)
        entry['6M_recovery'] = dict(
            n=int(len(d)), mean_t=round(rt.mean(), 2), mean_c=round(rc.mean(), 2),
            mean_diff=round(d.mean(), 2), ci_lo=round(lo, 2), ci_hi=round(hi, 2),
            p_boot=round(p_b, 4),
        )
    R['subgroup'][key] = entry

# ============================================================
# 8. 失访分析
# ============================================================
fu = df[df['pth_6m'].notna()]
lf = df[df['pth_6m'].isna()]
# 分组随访率（按各自组内分母计算）与完成随访者中的构成比是两个不同口径，
# 审稿意见指出后者不可称为"随访率"，此处显式区分。
fu_t_n = int((df['autotransplant'] == 1).sum())
fu_c_n = int((df['autotransplant'] == 0).sum())
fu_t_done = int(((df['autotransplant'] == 1) & df['pth_6m'].notna()).sum())
fu_c_done = int(((df['autotransplant'] == 0) & df['pth_6m'].notna()).sum())
R['attrition'] = dict(
    total=int(len(df)),
    completed_6m=int(len(fu)),
    lost_6m=int(len(lf)),
    pct_completed=round(len(fu) / len(df) * 100, 1),
    treated_total=fu_t_n, control_total=fu_c_n,
    treated_completed=fu_t_done, control_completed=fu_c_done,
    treated_lost=fu_t_n - fu_t_done, control_lost=fu_c_n - fu_c_done,
    treated_completion_rate=round(fu_t_done / fu_t_n * 100, 1),
    control_completion_rate=round(fu_c_done / fu_c_n * 100, 1),
    treated_loss_rate=round((1 - fu_t_done / fu_t_n) * 100, 1),
    control_loss_rate=round((1 - fu_c_done / fu_c_n) * 100, 1),
    # 以下为完成随访者中的组别构成比（非随访率）
    composition_treated_pct=round((fu['autotransplant'] == 1).mean() * 100, 1),
    composition_control_pct=round((fu['autotransplant'] == 0).mean() * 100, 1),
    tumor_diameter_fu=round(fu['tumor_diameter'].mean(), 3),
    tumor_diameter_lf=round(lf['tumor_diameter'].mean(), 3),
    smd_tumor=round(smd_continuous(fu['tumor_diameter'].dropna().values,
                                   lf['tumor_diameter'].dropna().values), 3),
    pth_preop_fu=round(fu['pth_preop_val'].mean(), 3),
    pth_preop_lf=round(lf['pth_preop_val'].mean(), 3),
    smd_pth=round(smd_continuous(fu['pth_preop_val'].dropna().values,
                                 lf['pth_preop_val'].dropna().values), 3),
)

# ============================================================
# 9. 输出
# ============================================================
# ============================================================
# 9. 有替换匹配的稳健推断复核（来自 19_replacement_inference.py）
#    审稿意见核心：472 对中对照仅 112 名独立个体（复用最多 48 次），
#    普通 Bootstrap/Wilcoxon 把复用当独立会低估标准误。
# ============================================================
_repl_path = os.path.join(BASE, 'replacement_inference.json')
if os.path.exists(_repl_path):
    with open(_repl_path, encoding='utf-8') as _f:
        R['replacement_robust'] = json.load(_f)
else:
    print('警告: replacement_inference.json 不存在，请先运行 19_replacement_inference.py')

with open(OUT, 'w', encoding='utf-8') as f:
    json.dump(R, f, ensure_ascii=False, indent=2)

print('=' * 74)
print('权威数值基准已生成')
print('=' * 74)
print(f'纳入 {R["cohort"]["eligible_rows"]} 例（移植 {R["cohort"]["eligible_treated"]} / '
      f'对照 {R["cohort"]["eligible_control"]}）；PS可分析 {R["cohort"]["ps_analytic_rows"]} 例')
print(f'统一匹配队列 {R["cohort"]["matched_pairs"]} 对；对照独立个体 '
      f'{R["cohort"]["control_individuals"]} 例，平均复用 {R["cohort"]["mean_reuse"]:.2f} 次，'
      f'最大 {R["cohort"]["max_reuse"]} 次')
print()
for k, v in R['pth'].items():
    print(f'PTH {k:<5} n={v["n"]:>3}  {v["sd_t_display"]} vs {v["sd_c_display"]}  '
          f'差值={v["mean_diff"]:+.3f} CI[{v["ci_lo"]:+.3f},{v["ci_hi"]:+.3f}] '
          f'p={v["p_boot"]:.4f} d={v["cohens_d"]:+.3f}')
print()
for k, v in R['recovery_ratio'].items():
    print(f'恢复率 {k:<4} n={v["n"]:>3}  {v["mean_t"]:.1f}% vs {v["mean_c"]:.1f}%  '
          f'差值={v["mean_diff"]:+.2f}pp p={v["p_boot"]:.4f}')
print()
for k, v in R['low_pth'].items():
    print(f'低PTH {k:<4} {v["display_t"]} vs {v["display_c"]}  '
          f'b={v["b"]} c={v["c"]}  McNemar p={v["p_mcnemar_exact"]:.4f}')
print()
for k, v in R['good_recovery'].items():
    print(f'良好恢复 {k:<4} {v["display_t"]} vs {v["display_c"]}  '
          f'b={v["b"]} c={v["c"]}  McNemar p={v["p_mcnemar_exact"]:.4f}')
print()
print('Holm 校正:', R['holm'])
print(f"E-value = {R['e_value']['e_value']}")
print(f"6M 剔除离群值: n={R['sensitivity_6m_outlier']['n_without']} "
      f"差值={R['sensitivity_6m_outlier']['diff_ex']:+.3f} "
      f"p={R['sensitivity_6m_outlier']['p_ex']:.4f}")
print(f"\n→ {OUT}")
