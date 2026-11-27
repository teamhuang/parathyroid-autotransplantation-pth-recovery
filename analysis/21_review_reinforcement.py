# -*- coding: utf-8 -*-
"""
审查后复核与补强（请求七，数据层）
==================================
把此前只存在于临时会话中的计算固化为可复现脚本，输出
analysis/review_reinforcement.json，供主稿与补充材料引用。

覆盖：
  1) 1:1 无替换匹配（135 对）的可复现实现；
  2) 二分类/恢复率结局的 CR1 聚类稳健推断（按独立对照聚类）；
  3) 各时间点在聚类稳健 P 下的 Holm 校正；
  4) 全切亚组的独立对照数与可推断性核查；
  5) 6 个月随访窗口（右截断）重算；
  6) 独立配对子集的 Rosenbaum 符号检验敏感性分析。

不修改任何 CSV / DOCX / 既有 JSON。
"""
import json
import os
import warnings

import numpy as np
import pandas as pd
from scipy import stats
from sklearn.linear_model import LogisticRegression
from sklearn.preprocessing import StandardScaler

warnings.filterwarnings('ignore')

BASE = 'F:/甲状腺 龙进/另一篇/analysis'
PREP = os.path.join(BASE, 'prepared_data.csv')
MF = os.path.join(BASE, 'matched_final.csv')
OUT = os.path.join(BASE, 'review_reinforcement.json')

prep = pd.read_csv(PREP)
mf = pd.read_csv(MF)
t = mf[mf.autotransplant == 1]
c = mf[mf.autotransplant == 0]

PS_COV = ['age', 'female', 'tumor_diameter', 't_stage_num', 'n_stage_num',
          'central_ln_dissect', 'central_ln_positive', 'lateral_neck_dissection',
          'total_thyroidectomy', 'pth_preop_val', 'ca_preop_val']
EXTRA = ['total_thyroidectomy', 'central_ln_dissect']
R = {}


# ------------------------------------------------------------
# 通用：CR1 聚类稳健方差（截距模型，按独立对照聚类）
# ------------------------------------------------------------
def cr1(diff, ids):
    diff = np.asarray(diff, dtype=float)
    ids = np.asarray(ids, dtype=str)
    G = len(np.unique(ids))
    N = len(diff)
    if G < 2 or N < 2:
        return dict(estimable=False, n=N, clusters=G)
    e = diff - diff.mean()
    s = sum(e[ids == k].sum() ** 2 for k in np.unique(ids))
    var = (G / (G - 1.0)) * s / (N ** 2)
    se = np.sqrt(var)
    crit = stats.t.ppf(0.975, G - 1)
    p = float(2 * stats.t.sf(abs(diff.mean() / se), G - 1)) if se > 0 else 1.0
    return dict(estimable=True, n=N, clusters=G, est=float(diff.mean()),
                se=float(se), lo=float(diff.mean() - crit * se),
                hi=float(diff.mean() + crit * se), p=p)


def naive_p(diff):
    diff = np.asarray(diff, dtype=float)
    se = diff.std(ddof=1) / np.sqrt(len(diff))
    return float(2 * stats.t.sf(abs(diff.mean() / se), len(diff) - 1))


def holm(pvals):
    """返回Holm校正后P（保持输入顺序）。"""
    p = np.asarray(pvals, dtype=float)
    m = len(p)
    order = np.argsort(p)
    adj = np.empty(m)
    running = 0.0
    for rank, idx in enumerate(order):
        running = max(running, (m - rank) * p[idx])
        adj[idx] = min(1.0, running)
    return adj


# ------------------------------------------------------------
# 1) 1:1 无替换匹配（与 07 主分析同一 PS 模型与卡钳）
# ------------------------------------------------------------
elig = prep.dropna(subset=['pth_preop', 'pth_pod1']).dropna(subset=PS_COV).copy()
X = StandardScaler().fit_transform(elig[PS_COV].values)
ps = LogisticRegression(max_iter=1000, random_state=42).fit(X, elig.autotransplant.values)
elig['ps_score'] = ps.predict_proba(X)[:, 1]
caliper = 0.2 * elig['ps_score'].std()

def match_no_replacement(order='asc'):
    """1:1 无替换最近邻匹配；order 指治疗组的遍历顺序。"""
    tr = elig[elig.autotransplant == 1].sort_values(
        'ps_score', ascending=(order == 'asc')).reset_index(drop=True)
    ct = elig[elig.autotransplant == 0].sort_values('ps_score').reset_index(drop=True)
    cal = 0.2 * elig['ps_score'].std()
    used = np.zeros(len(ct), dtype=bool)
    pairs = []
    for _, row in tr.iterrows():
        dist = np.abs(ct['ps_score'].values - row['ps_score'])
        dist[used] = np.inf
        j = int(np.argmin(dist))
        if dist[j] <= cal:
            used[j] = True
            pairs.append((row.name, j))
    a = tr.iloc[[i for i, _ in pairs]]['pth_pod1'].values
    b = ct.iloc[[j for _, j in pairs]]['pth_pod1'].values
    dif = a - b
    se = dif.std(ddof=1) / np.sqrt(len(dif))
    crit = stats.t.ppf(0.975, len(dif) - 1)
    return dict(n_pairs=int(len(pairs)), caliper=round(float(cal), 6),
                mean_diff=round(float(dif.mean()), 4),
                ci=[round(float(dif.mean() - crit * se), 4),
                    round(float(dif.mean() + crit * se), 4)],
                p_ttest=round(naive_p(dif), 4),
                p_wilcoxon=round(float(stats.wilcoxon(dif, zero_method='wilcox').pvalue), 4),
                order=order, diff_raw=dif)


# 主分析（07 脚本）以倾向性评分升序遍历治疗组；敏感性分析必须同口径。
nr_main = match_no_replacement('asc')
nr_alt = match_no_replacement('desc')
R['no_replacement_reproduced'] = {k: v for k, v in nr_main.items() if k != 'diff_raw'}
R['no_replacement_reproduced']['note'] = (
    '与主分析相同的升序遍历；此前记录为 135 对的结果来自降序遍历，'
    '仅作为匹配顺序敏感性的旁证，不是权威值')
R['no_replacement_order_variant'] = {k: v for k, v in nr_alt.items() if k != 'diff_raw'}
d_nr = nr_main['diff_raw']


# ------------------------------------------------------------
# 2) 配对数据 + 聚类稳健推断：PTH / 恢复率 / 二分类结局
# ------------------------------------------------------------
def paired(col, extra=None):
    cols = ['pair_id', '姓名', 'pth_preop', col] + (extra or []) + EXTRA
    a = t[cols].dropna(subset=[col])
    b = c[cols].dropna(subset=[col])
    return a.merge(b, on='pair_id', suffixes=('_t', '_c'))


def summarize(diff, ids, pct=False):
    d = np.asarray(diff, dtype=float)
    r = cr1(d, ids)
    if r.get('estimable'):
        r.update(naive_p=naive_p(d), mean_t=float(np.mean(d)))
        if pct:
            for k in ('est', 'se', 'lo', 'hi'):
                r[k] = round(r[k], 3)
    return r


R['cluster_robust_outcomes'] = {}
for col, lab in [('pth_pod1', 'POD1'), ('pth_2w', '2W'), ('pth_2m', '2M'), ('pth_6m', '6M')]:
    m = paired(col)
    R['cluster_robust_outcomes']['pth_' + lab] = summarize(
        (m[col + '_t'] - m[col + '_c']).values, m['姓名_c'])

# 恢复率（配对内计算，避免位置错位）
cols = ['pair_id', '姓名', 'pth_preop', 'pth_pod1', 'pth_2m', 'pth_6m'] + EXTRA
tt = t[cols].dropna(subset=['pth_preop'])
cc = c[cols].dropna(subset=['pth_preop'])
mm = tt.merge(cc, on='pair_id', suffixes=('_t', '_c'))
for col, lab in [('pth_pod1', 'POD1'), ('pth_2m', '2M'), ('pth_6m', '6M')]:
    s = mm.dropna(subset=[col + '_t', col + '_c'])
    d = (100 * s[col + '_t'] / s['pth_preop_t'] -
         100 * s[col + '_c'] / s['pth_preop_c']).values
    R['cluster_robust_outcomes']['recovery_' + lab] = summarize(d, s['姓名_c'], pct=True)

for col, lab in [('pth_pod1', 'POD1'), ('pth_2m', '2M'), ('pth_6m', '6M')]:
    s = mm.dropna(subset=[col + '_t', col + '_c'])
    d = ((s[col + '_t'] >= 0.7 * s['pth_preop_t']).astype(float) -
         (s[col + '_c'] >= 0.7 * s['pth_preop_c']).astype(float)).values
    R['cluster_robust_outcomes']['good_recovery_' + lab] = summarize(
        d * 100, s['姓名_c'], pct=True)

for col, lab in [('pth_pod1', 'POD1'), ('pth_2m', '2M'), ('pth_6m', '6M')]:
    s = mm.dropna(subset=[col + '_t', col + '_c'])
    d = ((s[col + '_t'] < 1.6).astype(float) -
         (s[col + '_c'] < 1.6).astype(float)).values
    R['cluster_robust_outcomes']['low_pth_' + lab] = summarize(
        d * 100, s['姓名_c'], pct=True)

# 6M 剔除极端值后的 CR1（极端值为移植组术后6月PTH最大者）
m6 = paired('pth_6m')
d6 = (m6.pth_6m_t - m6.pth_6m_c).values
m6b = m6.drop(m6.index[int(np.argmax(d6))])
d6b = (m6b.pth_6m_t - m6b.pth_6m_c).values
R['pth_6m_excluding_outlier_cr1'] = dict(
    outlier_value=float(m6.pth_6m_t.max()),
    cr1=cr1(d6b, m6b['姓名_c']))

# 主要比较家族 7 项的 Holm 校正：常规 P 取权威 Bootstrap P，稳健 P 取本脚本 CR1
AUTH = json.load(open(os.path.join(BASE, 'authoritative_numbers.json'), encoding='utf-8'))
FAMILY = ['pth_POD1', 'pth_2W', 'pth_2M', 'pth_6M',
          'recovery_POD1', 'recovery_2M', 'recovery_6M']
p_naive = [AUTH['pth'][k[4:]]['p_boot'] if k.startswith('pth_') else
           AUTH['recovery_ratio'][k[9:]]['p_boot'] for k in FAMILY]
p_cr = [R['cluster_robust_outcomes'][k]['p'] for k in FAMILY]
R['holm_family'] = {k: dict(naive_p=round(a, 6), naive_holm=round(b, 6),
                            cluster_p=round(cc, 6), cluster_holm=round(dd, 6))
                    for k, a, b, cc, dd in zip(FAMILY, p_naive, holm(p_naive),
                                                p_cr, holm(p_cr))}


# ------------------------------------------------------------
# 3) 全切亚组：配对数 vs 独立对照数
# ------------------------------------------------------------
R['subgroup_identity'] = {}
for key, lab in [(1, 'total'), (0, 'non_total')]:
    m = paired('pth_pod1')
    s = m[m.total_thyroidectomy_t == key]
    d = (s.pth_pod1_t - s.pth_pod1_c).values
    R['subgroup_identity'][lab] = dict(
        pairs=int(len(s)), independent_controls=int(s['姓名_c'].nunique()),
        mean_diff=round(float(d.mean()), 4), naive_p=round(naive_p(d), 4),
        cr1=cr1(d, s['姓名_c']))


# ------------------------------------------------------------
# 4) 6 个月随访窗口（右截断）——以数据中最后手术日作为观察终点
# ------------------------------------------------------------
prep['surgery_dt'] = pd.to_datetime(prep['手术日期'])
cutoff = prep['surgery_dt'].max()
prep['window_closed_6m'] = (prep['surgery_dt'] + pd.DateOffset(months=6)) <= cutoff


def attrition(df, label):
    d = df.dropna(subset=['pth_6m'])
    a = df[df.window_closed_6m]
    out = dict(label=label, total=int(len(df)),
               completed=int(len(d)), completion_pct=round(100 * len(d) / len(df), 2),
               window_closed_total=int(len(a)),
               window_closed_completed=int(a['pth_6m'].notna().sum()),
               window_closed_completion_pct=round(100 * a['pth_6m'].notna().sum() / len(a), 2) if len(a) else None,
               window_open_total=int((~df.window_closed_6m).sum()),
               window_open_completed=int(df.loc[~df.window_closed_6m, 'pth_6m'].notna().sum()))
    for g, name in [(1, 'treated'), (0, 'control')]:
        gg = df[df.autotransplant == g]
        ga = gg[gg.window_closed_6m]
        out[name] = dict(total=int(len(gg)), completed=int(gg['pth_6m'].notna().sum()),
                         completion_pct=round(100 * gg['pth_6m'].notna().sum() / len(gg), 2),
                         window_closed_total=int(len(ga)),
                         window_closed_completed=int(ga['pth_6m'].notna().sum()),
                         window_closed_completion_pct=round(100 * ga['pth_6m'].notna().sum() / len(ga), 2) if len(ga) else None)
    return out


eligible = prep.dropna(subset=['pth_preop', 'pth_pod1']).copy()
R['attrition'] = dict(
    cutoff_assumption=str(cutoff.date()),
    note='按数据中最晚手术日期推算观察终点；窗口闭合定义为手术日期+6个月≤该终点',
    raw=attrition(prep, 'raw_756'),
    eligible=attrition(eligible, 'eligible_664'))


# ------------------------------------------------------------
# 5) 独立配对子集上的 Rosenbaum 符号检验敏感性（配对真实独立）
# ------------------------------------------------------------
def rosenbaum_sign_bound(d, gamma, tail):
    """tail='low' 正差偏少、'high' 正差偏多；返回保守双侧界。"""
    d = np.asarray(d, dtype=float)
    d = d[d != 0]
    n = len(d)
    npos = int((d > 0).sum())
    pmax = gamma / (1 + gamma)
    if tail == 'high':
        p = 1 / (1 + gamma)
        return float(min(1.0, 2 * stats.binom.sf(npos - 1, n, p)))
    return float(min(1.0, 2 * stats.binom.cdf(npos, n, pmax)))


d_nr = d_nr[d_nr != 0]
tail = 'low' if (d_nr > 0).sum() < (d_nr < 0).sum() else 'high'
thresholds = []
for g in np.arange(1.0, 8.01, 0.01):
    if rosenbaum_sign_bound(d_nr, g, tail) >= 0.05:
        thresholds.append(round(float(g), 2))
    else:
        break
R['rosenbaum_independent_pairs'] = dict(
    n=int(len(d_nr)), positive=int((d_nr > 0).sum()),
    tail=tail,
    unadjusted_sign_p=round(float(2 * stats.binom.cdf(
        min((d_nr > 0).sum(), (d_nr < 0).sum()), len(d_nr), 0.5)), 4),
    gamma_threshold=thresholds[-1] if thresholds else 1.0,
    note=('无替换匹配中配对真实独立；符号检验 Rosenbaum 界。该子集中效应本身'
          '不显著（P=0.426），Γ 阈值仅作参考，不用于支持主分析的稳健性'))

with open(OUT, 'w', encoding='utf-8') as f:
    json.dump(R, f, ensure_ascii=False, indent=2)

print('=' * 72)
print('无替换匹配复现:', R['no_replacement_reproduced'])
print('全切亚组:', R['subgroup_identity'])
print('Holm(聚类P):', {k: (v['cluster_p'], v['cluster_holm']) for k, v in R['holm_family'].items()})
print('6M窗口:', R['attrition'])
print('Rosenbaum(独立配对):', R['rosenbaum_independent_pairs'])
print('输出:', OUT)
