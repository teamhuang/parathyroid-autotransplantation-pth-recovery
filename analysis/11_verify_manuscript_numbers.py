"""
独立核验脚本：直接从 matched_final.csv 复算正文所有数值
不依赖 03/04/07/07b 任何中间结论，仅用于交叉核对。
"""
import pandas as pd
import numpy as np
from scipy import stats
import json
import os

import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from paths import ANALYSIS_DIR as BASE, MATCHED_CSV, PREPARED_CSV
df = pd.read_csv(MATCHED_CSV)

# ---- 构建成对结构 ----
treated = df[df['autotransplant'] == 1].copy()
control = df[df['autotransplant'] == 0].copy()

print('=' * 78)
print('0. 队列构成')
print('=' * 78)
print(f'matched_final 总行数: {len(df)}')
print(f'移植组行数(对)  : {len(treated)}')
print(f'对照组行数(对)  : {len(control)}')
print(f'对照组独立个体数: {control["姓名"].nunique()}')
vc = control["姓名"].value_counts()
print(f'对照复用次数分布: max={vc.max()}, mean={len(control)/control["姓名"].nunique():.2f}, '
      f'复用>1次的个体数={(vc>1).sum()}')
print(f'独立对照个体数={control["姓名"].nunique()}, 被复用共{len(control)}次')

# ---- 时间点映射 ----
TP = {'POD1': 'pth_pod1', '2W': 'pth_2w', '2M': 'pth_2m', '6M': 'pth_6m'}

def paired_table(col):
    """构造严格配对的 (treated, control) 序列，按 pair_id 对齐。"""
    t = treated[['pair_id', '姓名', col, 'pth_preop']].dropna(subset=[col])
    c = control[['pair_id', '姓名', col, 'pth_preop']].dropna(subset=[col])
    m = t.merge(c, on='pair_id', suffixes=('_t', '_c'))
    return m

print()
print('=' * 78)
print('1. PTH 水平：各时间点配对比较（严格 pair_id 对齐）')
print('=' * 78)
pth_results = {}
for label, col in TP.items():
    m = paired_table(col)
    # 术前 PTH 需两者都非缺失
    m = m.dropna(subset=['pth_preop_t', 'pth_preop_c'])
    diff = m[f'{col}_t'].values - m[f'{col}_c'].values
    n = len(diff)
    mean_t, mean_c = m[f'{col}_t'].mean(), m[f'{col}_c'].mean()
    sd_t = m[f'{col}_t'].std(ddof=1)
    sd_c = m[f'{col}_c'].std(ddof=1)
    md = diff.mean()
    se_naive = diff.std(ddof=1) / np.sqrt(n)

    # Bootstrap CI
    rng = np.random.default_rng(42)
    boots = np.array([rng.choice(diff, n, replace=True).mean() for _ in range(2000)])
    lo, hi = np.percentile(boots, [2.5, 97.5])
    p_boot = 2 * min(np.mean(boots >= 0), np.mean(boots <= 0))

    # Shapiro-Wilk（配对差值）
    sw_stat, sw_p = stats.shapiro(diff) if n <= 5000 else (np.nan, np.nan)
    # Wilcoxon 符号秩
    w_stat, w_p = stats.wilcoxon(diff)

    d = md / diff.std(ddof=1)

    pth_results[label] = dict(
        n=n, mean_t=mean_t, mean_c=mean_c, sd_t=sd_t, sd_c=sd_c,
        md=md, ci_lo=lo, ci_hi=hi, p_boot=p_boot, p_wilcox=w_p,
        shapiro_p=sw_p, d=d,
    )
    print(f'{label}: n={n}  {mean_t:.2f}±{sd_t:.2f} vs {mean_c:.2f}±{sd_c:.2f}  '
          f'差值={md:+.3f}  95%CI[{lo:+.3f},{hi:+.3f}]  p_boot={p_boot:.4f}  '
          f'Wilcoxon p={w_p:.4f}  Shapiro p={sw_p:.4f}  d={d:+.3f}')

print()
print('=' * 78)
print('2. PTH 恢复率（连续：术后PTH/术前PTH×100%）—— 严格配对')
print('=' * 78)
rr_results = {}
for label, col in [('POD1', 'pth_pod1'), ('2M', 'pth_2m'), ('6M', 'pth_6m')]:
    m = paired_table(col).dropna(subset=['pth_preop_t', 'pth_preop_c'])
    rt = (m[f'{col}_t'] / m['pth_preop_t'] * 100).values
    rc = (m[f'{col}_c'] / m['pth_preop_c'] * 100).values
    diff = rt - rc
    n = len(diff)
    rng = np.random.default_rng(42)
    boots = np.array([rng.choice(diff, n, replace=True).mean() for _ in range(2000)])
    lo, hi = np.percentile(boots, [2.5, 97.5])
    p_boot = 2 * min(np.mean(boots >= 0), np.mean(boots <= 0))
    w_p = stats.wilcoxon(diff)[1]
    rr_results[label] = dict(n=n, mean_t=rt.mean(), mean_c=rc.mean(), md=diff.mean(),
                             ci_lo=lo, ci_hi=hi, p_boot=p_boot, p_wilcox=w_p,
                             d=diff.mean() / diff.std(ddof=1))
    print(f'{label}: n={n}  {rt.mean():.1f}% vs {rc.mean():.1f}%  差值={diff.mean():+.2f}pp  '
          f'95%CI[{lo:+.2f},{hi:+.2f}]  p_boot={p_boot:.4f}  Wilcoxon p={w_p:.4f}  '
          f'd={diff.mean()/diff.std(ddof=1):+.3f}')

print()
print('=' * 78)
print('3. 良好恢复率（二分类：恢复率≥70%）—— McNemar 精确检验')
print('=' * 78)
mc_results = {}
for label, col in [('POD1', 'pth_pod1'), ('2M', 'pth_2m'), ('6M', 'pth_6m')]:
    m = paired_table(col).dropna(subset=['pth_preop_t', 'pth_preop_c'])
    good_t = (m[f'{col}_t'] / m['pth_preop_t'] * 100) >= 70
    good_c = (m[f'{col}_c'] / m['pth_preop_c'] * 100) >= 70
    b = int((good_t & ~good_c).sum())   # 移植优
    c_ = int((~good_t & good_c).sum())  # 对照优
    n_pairs = len(m)
    # McNemar 精确（binomial）
    if b + c_ > 0:
        p_exact = stats.binomtest(b, b + c_, 0.5).pvalue
    else:
        p_exact = 1.0
    # 配对比例检验（bootstrap）
    diff = (good_t.values.astype(float) - good_c.values.astype(float))
    rng = np.random.default_rng(42)
    boots = np.array([rng.choice(diff, n_pairs, replace=True).mean() for _ in range(2000)])
    lo, hi = np.percentile(boots, [2.5, 97.5])
    p_boot = 2 * min(np.mean(boots >= 0), np.mean(boots <= 0))
    mc_results[label] = dict(n=n_pairs, pct_t=good_t.mean() * 100, pct_c=good_c.mean() * 100,
                             b=b, c=c_, p_exact=p_exact, p_boot=p_boot, ci_lo=lo, ci_hi=hi)
    print(f'{label}: n={n_pairs}  良好恢复率 {good_t.mean()*100:.1f}% vs {good_c.mean()*100:.1f}%  '
          f'不一致对 b={b} c={c_}  McNemar精确p={p_exact:.4f}  bootstrap p={p_boot:.4f}  '
          f'差值95%CI[{lo*100:+.1f}pp,{hi*100:+.1f}pp]')

print()
print('=' * 78)
print('4. 低PTH发生率（PTH<1.6 pg/mL）—— McNemar 精确检验')
print('=' * 78)
low_results = {}
for label, col in [('POD1', 'pth_pod1'), ('2M', 'pth_2m'), ('6M', 'pth_6m')]:
    m = paired_table(col)
    lt = m[f'{col}_t'] < 1.6
    lc = m[f'{col}_c'] < 1.6
    b = int((lt & ~lc).sum())
    c_ = int((~lt & lc).sum())
    n_pairs = len(m)
    p_exact = stats.binomtest(b, b + c_, 0.5).pvalue if (b + c_) > 0 else 1.0
    diff = lt.values.astype(float) - lc.values.astype(float)
    rng = np.random.default_rng(42)
    boots = np.array([rng.choice(diff, n_pairs, replace=True).mean() for _ in range(2000)])
    lo, hi = np.percentile(boots, [2.5, 97.5])
    p_boot = 2 * min(np.mean(boots >= 0), np.mean(boots <= 0))
    low_results[label] = dict(n=n_pairs, pct_t=lt.mean() * 100, pct_c=lc.mean() * 100,
                              b=b, c=c_, p_exact=p_exact, p_boot=p_boot)
    print(f'{label}: n={n_pairs}  低PTH {lt.mean()*100:.1f}% vs {lc.mean()*100:.1f}%  '
          f'b={b} c={c_}  McNemar精确p={p_exact:.4f}  bootstrap p={p_boot:.4f}')

print()
print('=' * 78)
print('5. Holm-Bonferroni 校正（主要比较家族：4个PTH时间点 + 3个恢复率时间点）')
print('=' * 78)
family = []
for label in TP:
    family.append((f'PTH {label}', pth_results[label]['p_boot']))
for label in ['POD1', '2M', '6M']:
    family.append((f'恢复率(连续) {label}', rr_results[label]['p_boot']))
family.sort(key=lambda x: x[1])
n = len(family)
adj = {}
prev = 0.0
for i, (name, p) in enumerate(family):
    a = min(1.0, (n - i) * p)
    a = max(a, prev)
    prev = a
    adj[name] = a
for name, p in sorted(family, key=lambda x: x[1]):
    print(f'  {name:<20} 原始p={p:.4f}   Holm校正后p={adj[name]:.4f}  '
          f'{"显著" if adj[name] < 0.05 else "ns"}')

print()
print('=' * 78)
print('6. E-value（POD1 PTH 连续结局，VanderWeele-Ding 法）')
print('=' * 78)
# Cohen's d -> 近似 RR（连续结局用 d/2 近似，VanderWeele & Ding 2017 建议）
d_pod1 = pth_results['POD1']['d']
md = pth_results['POD1']['md']
sd_pool = pth_results['POD1']['sd_t']
# 连续结局：把均值差转化为 risk difference -> RR 的近似
# RD = md / sd_pool (标准化均数差)，假设对照组均值为 mu0
mu0 = pth_results['POD1']['mean_c']
sd0 = pth_results['POD1']['sd_c']
mu1 = pth_results['POD1']['mean_t']
# 结局为"低PTH"时计算；此处以"PTH低于对照均值"作为近似 RR
# 更规范：用 ratio of mean risks 的近似：RR ≈ (mu0 + md/2) / mu0  的倒数关系不可靠
# 采用 VanderWeele-Ding 对连续结局的近似：把 mean difference 转成 delta，
# 再用 E-value = RR + sqrt(RR*(RR-1)), RR = exp(sqrt(d^2/4)) 型近似
from math import sqrt, exp
RR_approx = exp(abs(d_pod1) / 2)
e_value = RR_approx + sqrt(RR_approx * (RR_approx - 1))
print(f'  Cohen d (POD1) = {d_pod1:.4f}  (负值表示移植组更低)')
print(f'  近似 RR (exp(|d|/2)) = {RR_approx:.4f}')
print(f'  E-value = {e_value:.3f}')
print(f'  解读: 需存在强度超过 {e_value:.2f} 倍关联的未测量混杂因素，'
      f'才能完全解释 POD1 效应')

print()
print('=' * 78)
print('7. 失访分析')
print('=' * 78)
full = pd.read_csv(PREPARED_CSV)
print(f'全队列 {len(full)} 例; 有6M随访: {full["pth_6m"].notna().sum()} '
      f'({full["pth_6m"].notna().mean()*100:.1f}%)')
fu = full[full['pth_6m'].notna()]
lf = full[full['pth_6m'].isna()]
print(f'  肿瘤直径: 完成 {fu["tumor_diameter"].mean():.3f} vs 失访 {lf["tumor_diameter"].mean():.3f}')
print(f'  术前PTH : 完成 {fu["pth_preop_val"].mean():.3f} vs 失访 {lf["pth_preop_val"].mean():.3f}')

print()
print('=' * 78)
print('8. 导出核验 JSON')
print('=' * 78)
out = dict(
    control_individuals=int(control['姓名'].nunique()),
    control_rows=len(control),
    max_reuse=int(vc.max()),
    mean_reuse=len(control) / control['姓名'].nunique(),
    pth=pth_results, recovery_ratio=rr_results, mcnemar_good=mc_results,
    low_pth=low_results, holm=adj,
    e_value=e_value,
)
with open(f'{BASE}/verification_output.json', 'w', encoding='utf-8') as f:
    json.dump(out, f, ensure_ascii=False, indent=2, default=float)
print('  已保存 verification_output.json')
