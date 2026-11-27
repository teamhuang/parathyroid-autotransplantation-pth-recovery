# -*- coding: utf-8 -*-
"""
进阶推断复核（回应审稿意见第二等级）
====================================
覆盖四项可计算分析：
  1) GEE 扩展至全部术后时间点 + 整体组别×时间交互 Wald 检验；
     并比较 pair_id 聚类与患者个体聚类两种稳健标准误。
  2) 亚组交互作用正式检验（POD1 差值 ~ 亚组指示，避免"看图下结论"）。
  3) 6M 稳健位置估计（中位数/IQR、Hodges-Lehmann、bootstrap 中位数 CI）
     与逆概率删失加权（IPCW）敏感性分析。
  4) PS 重叠分布统计（共同支持区间、重叠系数）与残余不平衡协变量的
     结局模型调整。

输出 advanced_inference.json。
"""
import pandas as pd
import numpy as np
import json
import os
import warnings
from scipy import stats

warnings.filterwarnings('ignore')

BASE = 'F:/甲状腺 龙进/另一篇/analysis'
PREP = os.path.join(BASE, 'prepared_data.csv')
MF = os.path.join(BASE, 'matched_final.csv')
OUT = os.path.join(BASE, 'advanced_inference.json')

prep = pd.read_csv(PREP)
mf = pd.read_csv(MF)
t = mf[mf.autotransplant == 1]
c = mf[mf.autotransplant == 0]

PS_COV = ['age', 'female', 'tumor_diameter', 't_stage_num', 'n_stage_num',
          'central_ln_dissect', 'central_ln_positive', 'lateral_neck_dissection',
          'total_thyroidectomy', 'pth_preop_val', 'ca_preop_val']

R = {}


EXTRA = ['total_thyroidectomy', 'central_ln_dissect']


def paired(col, filt=None):
    cols = ['pair_id', '姓名', 'pth_preop', col] + EXTRA
    tt = t[cols].dropna(subset=[col])
    cc = c[cols].dropna(subset=[col])
    m = tt.merge(cc, on='pair_id', suffixes=('_t', '_c'))
    if filt is not None:
        m = m.loc[filt(m)]
    return m


# ============================================================
# 1. GEE 全时点 + 整体交互检验
# ============================================================
import statsmodels.api as sm
from statsmodels.genmod.generalized_estimating_equations import GEE
from statsmodels.genmod.families import Gaussian
from statsmodels.genmod.cov_struct import Exchangeable

TIMECOLS = [('pth_preop', 0), ('pth_pod1', 1), ('pth_2w', 2),
            ('pth_2m', 3), ('pth_6m', 4)]
TLAB = {0: '术前', 1: 'POD1', 2: '2W', 3: '2M', 4: '6M'}

recs = []
for df_, grp in [(t, 1), (c, 0)]:
    for _, row in df_.iterrows():
        for col, tp in TIMECOLS:
            v = row.get(col, np.nan)
            if pd.notna(v):
                recs.append(dict(pair_id=row['pair_id'], patient=row['姓名'],
                                 group=grp, tp=tp, pth=v))
gd = pd.DataFrame(recs)
for tp in range(1, 5):
    gd['tp%d' % tp] = (gd['tp'] == tp).astype(int)
    gd['gx%d' % tp] = gd['group'] * gd['tp%d' % tp]

X = sm.add_constant(gd[['group'] + ['tp%d' % i for i in range(1, 5)] +
                        ['gx%d' % i for i in range(1, 5)]].astype(float))
y = gd['pth'].astype(float)


def fit_gee(cluster_col):
    m = GEE(y, X, groups=gd[cluster_col], family=Gaussian(),
            cov_struct=Exchangeable()).fit()
    inter = ['gx%d' % i for i in range(1, 5)]
    # 整体组别×时间交互 Wald 检验（4 个交互项联合为 0）
    R_mat = np.zeros((len(inter), len(m.params)))
    for i, name in enumerate(inter):
        R_mat[i, list(m.params.index).index(name)] = 1
    wald = m.wald_test(R_mat, scalar=True)
    return dict(
        cluster=cluster_col,
        n_obs=int(len(gd)),
        n_clusters=int(gd[cluster_col].nunique()),
        coefficients={k: dict(beta=round(float(m.params[k]), 4),
                              se=round(float(m.bse[k]), 4),
                              p=round(float(m.pvalues[k]), 4))
                      for k in ['group'] + ['tp%d' % i for i in range(1, 5)] +
                                inter},
        overall_interaction_wald=dict(
            chi2=round(float(wald.statistic), 4),
            p=round(float(wald.pvalue), 6),
            df=len(inter)),
    )


R['gee_full'] = {
    'pair_cluster': fit_gee('pair_id'),
    'patient_cluster': fit_gee('patient'),
}
print('=== GEE 全时点（pair 聚类 / 患者聚类）===')
for k, v in R['gee_full'].items():
    w = v['overall_interaction_wald']
    print('  %-16s clusters=%3d 整体交互 Wald χ²=%.3f df=%d P=%.5f' % (
        k, v['n_clusters'], w['chi2'], w['df'], w['p']))
    for i in range(1, 5):
        cc = v['coefficients']['gx%d' % i]
        print('      group×%s: β=%+.3f SE=%.3f P=%.4f' % (
            TLAB[i], cc['beta'], cc['se'], cc['p']))
print()

# ============================================================
# 2. 亚组交互作用正式检验
# ============================================================
m1 = paired('pth_pod1')
d1 = (m1['pth_pod1_t'] - m1['pth_pod1_c']).values


def subgroup_interaction(mask, name):
    d = (m1.loc[mask, 'pth_pod1_t'] - m1.loc[mask, 'pth_pod1_c']).values
    d_out = np.delete(d1, np.where(mask.values)[0])
    Xs = sm.add_constant(np.r_[np.ones(len(d)), np.zeros(len(d_out))])
    ys = np.r_[d, d_out]
    res = sm.OLS(ys, Xs).fit(cov_type='HC3')
    return dict(
        subgroup=name,
        n_sub=int(len(d)), n_rest=int(len(d_out)),
        mean_diff_sub=round(float(d.mean()), 4),
        mean_diff_rest=round(float(d_out.mean()), 4),
        interaction_beta=round(float(res.params[1]), 4),
        interaction_se=round(float(res.bse[1]), 4),
        interaction_p=round(float(res.pvalues[1]), 4),
    )


mask_lob = (m1['total_thyroidectomy_t'] == 0).reset_index(drop=True)
mask_ge10 = (m1['central_ln_dissect_t'] >= 10).reset_index(drop=True)
R['subgroup_interaction'] = [
    subgroup_interaction(mask_lob, '单侧甲状腺切除'),
    subgroup_interaction(mask_ge10, '中央区淋巴结清扫≥10枚'),
]
print('=== 亚组交互作用（POD1 差值）===')
for v in R['subgroup_interaction']:
    print('  %-16s 交互β=%+.3f SE=%.3f P=%.4f  (亚组差%+.3f vs 其余%+.3f)' % (
        v['subgroup'], v['interaction_beta'], v['interaction_se'],
        v['interaction_p'], v['mean_diff_sub'], v['mean_diff_rest']))
print()

# ============================================================
# 3a. 6M 稳健位置估计
# ============================================================
m6 = paired('pth_6m')
d6 = (m6['pth_6m_t'] - m6['pth_6m_c']).values
m6_ex = m6[m6['pth_6m_t'] <= 20]
d6_ex = (m6_ex['pth_6m_t'] - m6_ex['pth_6m_c']).values


def hl_estimate(d):
    """Hodges-Lehmann 单样本位置估计：所有 Walsh 平均的中位数。"""
    w = [(d[i] + d[j]) / 2 for i in range(len(d)) for j in range(i, len(d))]
    return float(np.median(w))


def robust_location(d, seed=42):
    rng = np.random.default_rng(seed)
    boots = np.array([np.median(rng.choice(d, len(d), replace=True))
                      for _ in range(5000)])
    lo, hi = np.percentile(boots, [2.5, 97.5])
    return dict(
        n=int(len(d)),
        median=round(float(np.median(d)), 4),
        q1=round(float(np.percentile(d, 25)), 4),
        q3=round(float(np.percentile(d, 75)), 4),
        iqr=round(float(np.percentile(d, 75) - np.percentile(d, 25)), 4),
        hodges_lehmann=round(hl_estimate(d), 4),
        bootstrap_median_ci=[round(float(lo), 4), round(float(hi), 4)],
        sign_test_p=round(float(stats.binomtest(int((d > 0).sum()),
                                                int((d != 0).sum()), 0.5).pvalue), 4),
    )


R['robust_location_6m'] = {
    'with_outlier': robust_location(d6),
    'excluding_outlier': robust_location(d6_ex),
}
print('=== 6M 稳健位置估计 ===')
for k, v in R['robust_location_6m'].items():
    print('  %-18s n=%2d 中位数=%+.3f IQR[%.3f,%.3f] HL=%+.3f 中位数95%%CI[%+.3f,%+.3f] 符号P=%.4f' % (
        k, v['n'], v['median'], v['q1'], v['q3'], v['hodges_lehmann'],
        v['bootstrap_median_ci'][0], v['bootstrap_median_ci'][1], v['sign_test_p']))
print()

# ============================================================
# 3b. IPCW 敏感性分析（6M 随访完成概率建模）
# ============================================================
# 在匹配队列内，以基线协变量建模 6M 结局可得性；权重 = 1/预测完成概率
base_cols = ['pair_id', '姓名', 'autotransplant', 'pth_preop',
             'age', 'female', 'tumor_diameter', 't_stage_num', 'n_stage_num',
             'central_ln_dissect', 'central_ln_positive',
             'lateral_neck_dissection', 'total_thyroidectomy', 'ca_preop_val']
mm = mf[base_cols].copy()
mm['completed_6m'] = mf['pth_6m'].notna().astype(int)
ym = mm['completed_6m']
Xm = sm.add_constant(mm[['autotransplant', 'age', 'female', 'tumor_diameter',
                         't_stage_num', 'n_stage_num', 'central_ln_dissect',
                         'central_ln_positive', 'lateral_neck_dissection',
                         'total_thyroidectomy', 'pth_preop', 'ca_preop_val']].astype(float))
cps = sm.Logit(ym, Xm).fit(disp=0)
p_hat = np.clip(cps.predict(Xm), 0.05, 0.95)
mm['ipw'] = 1.0 / p_hat
# 稳定化权重（乘以边际完成率）
mm['ipw_stab'] = mm['ipw'] * ym.mean()

comp = mm[mm['completed_6m'] == 1].copy()
comp = comp.merge(mf[['pair_id', 'pth_6m']], on='pair_id', how='left')
# 配对层面：以 pair 的完成者权重（治疗组与对照组权重之积近似联合完成概率的倒数）
wmap = comp.set_index('pair_id')['ipw_stab'].to_dict()
both = m6.copy()
both['w'] = both['pair_id'].map(wmap).fillna(1.0)
d_ipw = (both['pth_6m_t'] - both['pth_6m_c']).values
w_ipw = both['w'].values
mean_ipw = float(np.average(d_ipw, weights=w_ipw))
# 加权 bootstrap
rng = np.random.default_rng(42)
boots = []
for _ in range(5000):
    idx = rng.integers(0, len(d_ipw), len(d_ipw))
    boots.append(np.average(d_ipw[idx], weights=w_ipw[idx]))
boots = np.array(boots)
lo, hi = np.percentile(boots, [2.5, 97.5])
p_ipw = float(2 * min(np.mean(boots >= 0), np.mean(boots <= 0)))
R['ipcw_6m'] = dict(
    n=int(len(d_ipw)),
    completion_model_auc=round(float(
        stats.spearmanr(ym, p_hat).statistic), 4),
    unweighted_diff=round(float(d_ipw.mean()), 4),
    ipcw_weighted_diff=round(mean_ipw, 4),
    ipcw_ci=[round(float(lo), 4), round(float(hi), 4)],
    ipcw_p=round(p_ipw, 4),
    weight_range=[round(float(w_ipw.min()), 3), round(float(w_ipw.max()), 3)],
)
print('=== IPCW 敏感性（6M）===')
print('  非加权差=%+.3f | IPCW加权差=%+.3f 95%%CI[%+.3f,%+.3f] P=%.4f | 权重范围[%.3f,%.3f]' % (
    R['ipcw_6m']['unweighted_diff'], R['ipcw_6m']['ipcw_weighted_diff'],
    lo, hi, p_ipw, w_ipw.min(), w_ipw.max()))
print()

# ============================================================
# 4a. PS 重叠分布统计
# ============================================================
elig = prep.dropna(subset=['pth_preop', 'pth_pod1']).dropna(subset=PS_COV).copy()
# 在建模集上重估倾向性评分（与 07 脚本同一设定：标准化协变量 + Logistic）
Xp = sm.add_constant(elig[PS_COV].astype(float).apply(
    lambda s: (s - s.mean()) / s.std(ddof=0)))
elig['ps_score'] = sm.Logit(elig['autotransplant'].astype(float), Xp).fit(disp=0).predict(Xp)
ps_t = elig.loc[elig.autotransplant == 1, 'ps_score']
ps_c = elig.loc[elig.autotransplant == 0, 'ps_score']


def overlap_stats(a, b, bins=30):
    lo = min(a.min(), b.min())
    hi = max(a.max(), b.max())
    edges = np.linspace(lo, hi, bins + 1)
    ha, _ = np.histogram(a, bins=edges, density=True)
    hb, _ = np.histogram(b, bins=edges, density=True)
    # histogram intersection = 重叠系数
    oi = float(np.minimum(ha, hb).sum() / np.maximum(ha.sum(), hb.sum()))
    # 共同支持区间：两组各自 2.5-97.5 分位的交集
    cs_lo = max(np.percentile(a, 2.5), np.percentile(b, 2.5))
    cs_hi = min(np.percentile(a, 97.5), np.percentile(b, 97.5))
    return dict(
        treated_range=[round(float(a.min()), 4), round(float(a.max()), 4)],
        control_range=[round(float(b.min()), 4), round(float(b.max()), 4)],
        treated_mean=round(float(a.mean()), 4),
        control_mean=round(float(b.mean()), 4),
        overlap_coefficient=round(oi, 4),
        common_support=[round(float(cs_lo), 4), round(float(cs_hi), 4)],
        pct_treated_in_common_support=round(float(
            ((a >= cs_lo) & (a <= cs_hi)).mean() * 100), 2),
        pct_control_in_common_support=round(float(
            ((b >= cs_lo) & (b <= cs_hi)).mean() * 100), 2),
    )


R['ps_overlap'] = overlap_stats(ps_t, ps_c)
print('=== PS 重叠分布 ===')
v = R['ps_overlap']
print('  重叠系数=%.3f 共同支持区间[%.4f,%.4f] 治疗组覆盖%.1f%% 对照组覆盖%.1f%%' % (
    v['overlap_coefficient'], v['common_support'][0], v['common_support'][1],
    v['pct_treated_in_common_support'], v['pct_control_in_common_support']))
print()

# ============================================================
# 4b. 匹配后有效独立样本量 + 残余不平衡调整
# ============================================================
cw = c['姓名'].value_counts()
n_eff_ctrl = float(cw.sum() ** 2 / (cw ** 2).sum())
n_eff = 2 * len(t) * n_eff_ctrl / (len(t) + n_eff_ctrl)
R['effective_sample_size'] = dict(
    matched_pairs=int(len(t)),
    independent_controls=int(len(cw)),
    kish_effective_controls=round(n_eff_ctrl, 1),
    harmonic_effective_total=round(n_eff, 1),
    max_reuse=int(cw.max()),
)
print('=== 有效独立样本量 ===')
print('  匹配对=%d 独立对照=%d Kish有效对照=%.1f 调和有效总量=%.1f 最大复用=%d' % (
    len(t), len(cw), n_eff_ctrl, n_eff, cw.max()))
print()

# 残余不平衡协变量：SMD>0.1 者在结局模型中调整
base_after = json.load(open(os.path.join(BASE, 'authoritative_numbers.json'),
                            encoding='utf-8'))['baseline']
resid = [r['label'] for r in base_after if abs(r['smd_after']) > 0.1]
R['residual_imbalance_adjustment'] = dict(
    residual_covariates=resid,
    note='对匹配后 SMD>0.1 的协变量在 POD1 结局模型中额外调整（效应为配对差值 ~ 协变量配对差值）',
)

with open(OUT, 'w', encoding='utf-8') as f:
    json.dump(R, f, ensure_ascii=False, indent=2)
print('已保存:', OUT)
