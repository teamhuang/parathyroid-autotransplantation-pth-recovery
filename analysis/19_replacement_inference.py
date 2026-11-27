# -*- coding: utf-8 -*-
"""
有替换匹配的稳健统计推断复核（Replacement-robust inference audit）
==================================================================
回应审稿意见：1:1 有替换 PSM 产生 472 对，但对照仅 112 名独立患者
（91 名被复用，平均 4.21 次，最多 48 次）；治疗组亦有 6 名复用。
直接对 472 个差值做普通 Bootstrap / Wilcoxon 会把同一患者当成多个
独立观测，从而低估标准误。

本脚本对同一配对差值并行比较 5 种推断方法：
  A. naive_pair_boot   ：现有方法（按匹配对重抽样）——审计基线
  B. cluster_boot_ctrl ：按独立对照个体聚类重抽样（审稿人建议）
  C. cr1_ctrl          ：以对照个体为聚类的 CR1 稳健方差（sandwich）
  D. cr1_twoway        ：对照 + 治疗个体双向聚类稳健方差
  E. wilcoxon_cluster  ：按对照个体聚合差值后的 Wilcoxon（避免伪独立）

输出 replacement_inference.json，供 12 号权威数值脚本与手稿引用。
"""
import pandas as pd
import numpy as np
import json
import os
from scipy import stats

BASE = 'F:/甲状腺 龙进/另一篇/analysis'
MF = os.path.join(BASE, 'matched_final.csv')
OUT = os.path.join(BASE, 'replacement_inference.json')

mf = pd.read_csv(MF)
t = mf[mf.autotransplant == 1]
c = mf[mf.autotransplant == 0]
N_BOOT = 5000
SEED = 42


def cluster_indices(ids):
    """返回 {cluster_id: [行下标, ...]}"""
    g = {}
    for i, x in enumerate(ids):
        g.setdefault(x, []).append(i)
    return g


def boot_p(boots):
    return float(2 * min(np.mean(boots >= 0), np.mean(boots <= 0)))


def ci_from_boots(boots):
    return np.percentile(boots, [2.5, 97.5])


def cr1_var(diff, ids):
    """CR1 聚类稳健方差（截距模型，含 G/(G-1) 小样本修正）。"""
    g = cluster_indices(ids)
    G = len(g)
    N = len(diff)
    e = diff - diff.mean()
    s = sum(e[idx].sum() ** 2 for idx in g.values())
    return (G / (G - 1.0)) * s / (N ** 2), G


def audit(diff, ctrl_ids, treat_ids):
    N = len(diff)
    d_bar = float(diff.mean())

    # A. 现有：按匹配对重抽样（伪独立）
    rng = np.random.default_rng(SEED)
    boots_a = np.array([rng.choice(diff, N, replace=True).mean() for _ in range(N_BOOT)])
    lo_a, hi_a = ci_from_boots(boots_a)

    # B. 按独立对照个体聚类重抽样：同一对照的所有配对同进同出
    gc = cluster_indices(ctrl_ids)
    keys = list(gc.keys())
    G = len(keys)
    rng = np.random.default_rng(SEED)
    boots_b = np.empty(N_BOOT)
    for b in range(N_BOOT):
        drawn = rng.choice(keys, size=G, replace=True)
        idx = np.concatenate([gc[k] for k in drawn])
        boots_b[b] = diff[idx].mean()
    lo_b, hi_b = ci_from_boots(boots_b)

    # C. CR1：对照个体聚类稳健方差
    var_c, G_c = cr1_var(diff, ctrl_ids)
    se_c = np.sqrt(var_c)
    t_c = d_bar / se_c
    p_c = float(2 * stats.t.sf(abs(t_c), df=G_c - 1))
    crit_c = stats.t.ppf(0.975, df=G_c - 1)

    # D. CR1 双向聚类：var_ctrl + var_treat - var_pair
    var_t, G_t = cr1_var(diff, treat_ids)
    var_pair = diff.var(ddof=1) / N  # 按 pair 聚类（每 pair 一个观测）= iid 方差
    var_2w = max(var_c + var_t - var_pair, 1e-12)
    se_2w = np.sqrt(var_2w)
    G_2w = min(G_c, G_t)
    p_2w = float(2 * stats.t.sf(abs(d_bar / se_2w), df=G_2w - 1))
    crit_2w = stats.t.ppf(0.975, df=G_2w - 1)

    # E. 按对照个体聚合后的 Wilcoxon（112 个独立簇）
    ctrl_means = np.array([diff[idx].mean() for idx in gc.values()])
    p_wc = float(stats.wilcoxon(ctrl_means)[1])
    naive_w = float(stats.wilcoxon(diff)[1])

    return dict(
        n=N,
        mean_diff=round(d_bar, 4),
        n_independent_controls=G,
        n_independent_treated=int(len(set(treat_ids))),
        # A
        naive_pair_boot=dict(
            ci_lo=round(float(lo_a), 4), ci_hi=round(float(hi_a), 4),
            p=round(boot_p(boots_a), 4), se=round(float(boots_a.std(ddof=1)), 4)),
        # B
        cluster_boot_ctrl=dict(
            ci_lo=round(float(lo_b), 4), ci_hi=round(float(hi_b), 4),
            p=round(boot_p(boots_b), 4), se=round(float(boots_b.std(ddof=1)), 4)),
        # C
        cr1_ctrl=dict(
            se=round(float(se_c), 4),
            ci_lo=round(d_bar - crit_c * se_c, 4),
            ci_hi=round(d_bar + crit_c * se_c, 4),
            p=p_c, df=G_c - 1),
        # D
        cr1_twoway=dict(
            se=round(float(se_2w), 4),
            ci_lo=round(d_bar - crit_2w * se_2w, 4),
            ci_hi=round(d_bar + crit_2w * se_2w, 4),
            p=p_2w, df=G_2w - 1),
        # E
        wilcoxon=dict(
            naive_pair_p=round(naive_w, 4),
            cluster_level_p=round(p_wc, 4),
            n_clusters=G),
        # 发散程度审计
        se_inflation=dict(
            cluster_boot_vs_naive=round(float(boots_b.std(ddof=1) / boots_a.std(ddof=1)), 3),
            cr1_ctrl_vs_naive=round(float(se_c / boots_a.std(ddof=1)), 3)),
    )


R = {}
for lab, col in [('POD1', 'pth_pod1'), ('2W', 'pth_2w'), ('2M', 'pth_2m'), ('6M', 'pth_6m')]:
    m = t[['pair_id', '姓名', col]].dropna(subset=[col]).merge(
        c[['pair_id', '姓名', col]].dropna(subset=[col]),
        on='pair_id', suffixes=('_t', '_c'))
    # 6M 极端值另在权威脚本处理；此处为含全部病例的主分析
    diff = (m[f'{col}_t'] - m[f'{col}_c']).values
    R[lab] = audit(diff, m['姓名_c'].values, m['姓名_t'].values)

with open(OUT, 'w', encoding='utf-8') as f:
    json.dump(R, f, ensure_ascii=False, indent=2)

print('=== 有替换匹配稳健推断复核（%d 次 bootstrap）===' % N_BOOT)
print('%-5s %-22s %-22s %-22s %-22s %s' % (
    '时点', 'naive pair boot', 'cluster boot (ctrl)', 'CR1 ctrl', 'CR1 双向', 'Wilcoxon naive/cluster'))
for lab, v in R.items():
    print('%-5s CI[%6.3f,%6.3f] p=%-6.4f CI[%6.3f,%6.3f] p=%-6.4f '
          'CI[%6.3f,%6.3f] p=%-6.4f CI[%6.3f,%6.3f] p=%-6.4f %.4f/%.4f' % (
        lab,
        v['naive_pair_boot']['ci_lo'], v['naive_pair_boot']['ci_hi'], v['naive_pair_boot']['p'],
        v['cluster_boot_ctrl']['ci_lo'], v['cluster_boot_ctrl']['ci_hi'], v['cluster_boot_ctrl']['p'],
        v['cr1_ctrl']['ci_lo'], v['cr1_ctrl']['ci_hi'], v['cr1_ctrl']['p'],
        v['cr1_twoway']['ci_lo'], v['cr1_twoway']['ci_hi'], v['cr1_twoway']['p'],
        v['wilcoxon']['naive_pair_p'], v['wilcoxon']['cluster_level_p']))
print()
print('=== 标准误膨胀倍数（稳健 / naive）===')
for lab, v in R.items():
    print('  %-5s cluster boot %.2f× | CR1(ctrl) %.2f×' % (
        lab, v['se_inflation']['cluster_boot_vs_naive'], v['se_inflation']['cr1_ctrl_vs_naive']))
print()
print('已保存:', OUT)
