"""
Nature 风格出版级插图重绘（英文标签版）
==========================================
依据《Nature风格科研插图自动绘制与出版级导出提示词》执行。

输出目录结构：
  figures/panels/    panel_A.png(600dpi) / panel_A.pdf(矢量)
  figures/combined/  Figure_1.pdf(矢量) / Figure_1.png(600dpi)
  figures/source/    plot_figure1.py（本脚本）
  figures/README.txt

规范要点：
- 独立子图内部无 A/B/C 面板编号；编号仅在组合图中添加
- Arial 8 pt；子图编号 Arial Bold 10 pt；X 轴类别标签 45°/right/anchor
- 纯白背景；PNG 600 dpi；PDF 矢量（pdf.fonttype=42）
- 配色：深蓝 #1F4E79 / 青绿 #2E8B8B / 柔和橙 #E8A33D / 砖红 #C0504D / 深灰 #4D4D4D
- 同一组别在同组图内颜色一致；线型与标记形状辅助区分（色觉障碍友好）
- 不生成 SVG

数据来源：analysis/matched_final.csv + analysis/authoritative_numbers.json
（与正文、表格同源）
"""
import os
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager
import scipy
from scipy import stats

# ============================================================
# 0. 路径与常量
# ============================================================
BASE = 'F:/甲状腺 龙进/另一篇'
FIG_ROOT = os.path.join(BASE, 'figures')
PANEL_DIR = os.path.join(FIG_ROOT, 'panels')
COMBINED_DIR = os.path.join(FIG_ROOT, 'combined')
SOURCE_DIR = os.path.join(FIG_ROOT, 'source')
ANA = os.path.join(BASE, 'analysis')

for d in (PANEL_DIR, COMBINED_DIR, SOURCE_DIR):
    os.makedirs(d, exist_ok=True)

N = json.load(open(os.path.join(ANA, 'authoritative_numbers.json'), encoding='utf-8'))

# ---------- 字体：Arial（缺失则明确报错，不静默替换） ----------
try:
    font_manager.findfont('Arial', fallback_to_default=False)
    ARIAL_AVAILABLE = True
except Exception:
    ARIAL_AVAILABLE = False

if not ARIAL_AVAILABLE:
    raise RuntimeError(
        'Arial 字体不可用。按提示词要求不得静默替换字体，'
        '请安装 Arial 或改用其他可用无衬线字体后重试。')

plt.rcParams.update({
    'font.family': 'Arial',
    'font.size': 8,
    'axes.labelsize': 8,
    'xtick.labelsize': 8,
    'ytick.labelsize': 8,
    'legend.fontsize': 8,
    'pdf.fonttype': 42,          # TrueType 嵌入 -> PDF 文字可编辑
    'ps.fonttype': 42,
    'pdf.compression': 6,
    'axes.unicode_minus': False,
    'figure.facecolor': 'white',
    'axes.facecolor': 'white',
    'savefig.facecolor': 'white',
})

BLUE = '#1F4E79'      # 深蓝：自体移植组
TEAL = '#2E8B8B'      # 青绿：对照组
ORANGE = '#E8A33D'    # 柔和橙：参考阈值
BRICK = '#C0504D'     # 砖红：显著/负向
GREY = '#4D4D4D'      # 深灰：文字与辅助线

DPI = 600

# ============================================================
# 1. 数据载入（严格 pair_id 对齐）
# ============================================================
mf = pd.read_csv(os.path.join(ANA, 'matched_final.csv'))
t_all = mf[mf['autotransplant'] == 1]
c_all = mf[mf['autotransplant'] == 0]


def aligned(col):
    """按 pair_id 严格对齐配对；始终携带 pth_preop。"""
    t = t_all[['pair_id', 'pth_preop', col]].dropna(subset=[col])
    c = c_all[['pair_id', 'pth_preop', col]].dropna(subset=[col])
    m = t.merge(c, on='pair_id', suffixes=('_t', '_c'))
    return m.dropna(subset=['pth_preop_t', 'pth_preop_c'])


# ============================================================
# 2. 通用绘图工具
# ============================================================
def style_axes(ax, ylabel=None, xlabel=None, grid_axis=None):
    for s in ['top', 'right']:
        ax.spines[s].set_visible(False)
    for s in ['left', 'bottom']:
        ax.spines[s].set_linewidth(0.6)
        ax.spines[s].set_color(GREY)
    ax.tick_params(width=0.6, length=2.5, labelsize=8, colors=GREY,
                   direction='out')
    if ylabel:
        ax.set_ylabel(ylabel)
    if xlabel:
        ax.set_xlabel(xlabel)
    if grid_axis:
        ax.grid(axis=grid_axis, color='#DDDDDD', linewidth=0.4, zorder=0)
        ax.set_axisbelow(True)
    return ax


def save_fig(fig, png_path, pdf_path):
    fig.savefig(png_path, dpi=DPI, bbox_inches='tight', pad_inches=0.02)
    fig.savefig(pdf_path, format='pdf', bbox_inches='tight', pad_inches=0.02)
    plt.close(fig)


# ============================================================
# 3. Panel A — Love plot（匹配前后 SMD）
# ============================================================
EN_BY_VAR = {
    'age': 'Age (years)',
    'female': 'Sex (female, %)',
    'tumor_diameter': 'Tumour diameter (cm)',
    't_stage_num': 'T stage',
    'n_stage_num': 'N stage',
    'central_ln_dissect': 'Central nodes dissected',
    'central_ln_positive': 'Central node metastasis',
    'lateral_neck_dissection': 'Lateral neck dissection',
    'total_thyroidectomy': 'Total thyroidectomy',
    'pth_preop_val': 'Preoperative PTH (pg ml-1)',
    'ca_preop_val': 'Preoperative calcium (mmol l-1)',
}
# 兼容按中文标签的备用映射
EN_BY_LABEL = {
    '年龄（岁）': 'Age (years)',
    '女性': 'Sex (female, %)',
    '性别（女，%）': 'Sex (female, %)',
    '肿瘤直径（cm）': 'Tumour diameter (cm)',
    'T分期': 'T stage',
    'N分期': 'N stage',
    '中央区淋巴结清扫数': 'Central nodes dissected',
    '中央区淋巴结转移': 'Central node metastasis',
    '侧颈淋巴结清扫': 'Lateral neck dissection',
    '侧颈清扫': 'Lateral neck dissection',
    '全甲状腺切除': 'Total thyroidectomy',
    '术前PTH（pg/mL）': 'Preoperative PTH (pg ml-1)',
    '术前血钙（mmol/L）': 'Preoperative calcium (mmol l-1)',
}
MISSING_LABELS = []


def en_label(row):
    """协变量英文标签：优先按 var 字段映射，其次按中文标签映射。"""
    key = row.get('var')
    if key in EN_BY_VAR:
        return EN_BY_VAR[key]
    lab = row.get('label', '')
    if lab in EN_BY_LABEL:
        return EN_BY_LABEL[lab]
    MISSING_LABELS.append(lab)
    return lab


def draw_a(ax):
    rows = N['baseline']
    labels = [en_label(r) for r in rows]
    before = np.array([r['smd_before'] for r in rows])
    after = np.array([r['smd_after'] for r in rows])
    y = np.arange(len(labels))

    ax.hlines(y, 0, before, color=BRICK, linewidth=0.9, alpha=0.55, zorder=2)
    ax.scatter(before, y, s=30, facecolors='none', edgecolors=BRICK,
               linewidths=1.0, zorder=3, label='Before matching')
    ax.hlines(y, 0, after, color=BLUE, linewidth=0.9, alpha=0.55, zorder=2)
    ax.scatter(after, y, s=26, marker='s', facecolors='none',
               edgecolors=BLUE, linewidths=1.0, zorder=4, label='After matching')

    ax.axvline(0.1, color=ORANGE, linestyle='--', linewidth=0.8, zorder=1)
    ax.axvline(0.2, color=ORANGE, linestyle=':', linewidth=0.8, zorder=1)
    ax.text(0.105, -0.75, '0.1', color=ORANGE, fontsize=7,
            va='center', ha='left')
    ax.text(0.205, -0.75, '0.2', color=ORANGE, fontsize=7,
            va='center', ha='left')
    # 标注匹配后最大 SMD（审稿意见：Love plot 需给出 SMD 数值与参考线）
    after_max = float(np.max(np.abs(after)))
    ax.text(0.99, 0.97,
            'after-matching max SMD = %.3f' % after_max,
            transform=ax.transAxes, fontsize=6, color=BLUE,
            ha='right', va='top')

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=7)
    ax.set_ylim(len(labels) - 0.3, -1.1)
    ax.set_xlim(-0.02, 0.66)
    ax.set_xlabel('Standardized mean difference (SMD)')
    style_axes(ax, grid_axis='x')
    ax.legend(frameon=False, loc='lower right', fontsize=7,
              handletextpad=0.4, borderpad=0.2)


# ============================================================
# 4. Panel B — PTH 纵向轨迹
# ============================================================
def draw_b(ax):
    pts = [('Preoperative', None), ('1 day', 'POD1'), ('2 weeks', '2W'),
           ('2 months', '2M'), ('6 months', '6M')]
    xs, yt, yc, et, ec = [], [], [], [], []
    # 术前点：取统一匹配队列内按 pair_id 对齐的术前 PTH（与后续时点同口径）
    tt = t_all[['pair_id', 'pth_preop', 'pth_pod1']].dropna(subset=['pth_pod1'])
    cc = c_all[['pair_id', 'pth_preop', 'pth_pod1']].dropna(subset=['pth_pod1'])
    mpre = tt.merge(cc, on='pair_id', suffixes=('_t', '_c'))
    pre_t_mean = mpre['pth_preop_t'].mean()
    pre_c_mean = mpre['pth_preop_c'].mean()
    pre_t_se = mpre['pth_preop_t'].std(ddof=1) / np.sqrt(len(mpre))
    pre_c_se = mpre['pth_preop_c'].std(ddof=1) / np.sqrt(len(mpre))

    for i, (lab, key) in enumerate(pts):
        xs.append(i)
        if key is None:
            yt.append(pre_t_mean); yc.append(pre_c_mean)
            et.append(pre_t_se); ec.append(pre_c_se)
        else:
            d = N['pth'][key]
            yt.append(d['mean_t']); yc.append(d['mean_c'])
            et.append(d['sd_t'] / np.sqrt(d['n']))
            ec.append(d['sd_c'] / np.sqrt(d['n']))

    ax.errorbar(xs, yt, yerr=et, color=BLUE, marker='o', markersize=4.0,
                linewidth=1.1, capsize=2, capthick=0.8, elinewidth=0.8,
                label='Autotransplantation (n=%d pairs)'
                      % N['cohort']['matched_pairs'], zorder=3)
    ax.errorbar(xs, yc, yerr=ec, color=TEAL, marker='s', markersize=3.6,
                linewidth=1.1, linestyle='--', capsize=2, capthick=0.8,
                elinewidth=0.8, label='No autotransplantation', zorder=3)

    ax.annotate('***', xy=(1, min(yt[1], yc[1]) - 0.45),
                ha='center', va='top', fontsize=10, color=BRICK)

    ax.set_xticks(xs)
    ax.set_xticklabels([p[0] for p in pts], rotation=45, ha='right',
                       rotation_mode='anchor')
    ax.set_ylabel('Serum PTH (pg ml-1)')
    ax.set_ylim(0, 7.6)
    style_axes(ax, grid_axis='y')
    ax.legend(frameon=False, loc='upper right', fontsize=7,
              handletextpad=0.4, borderpad=0.2)


# ============================================================
# 5. Panel C — PTH 恢复率
# ============================================================
def draw_c(ax):
    keys = ['POD1', '2M', '6M']
    labs = ['1 day', '2 months', '6 months']
    tt = [N['recovery_ratio'][k]['mean_t'] for k in keys]
    tc = [N['recovery_ratio'][k]['mean_c'] for k in keys]
    ns = [N['recovery_ratio'][k]['n'] for k in keys]
    x = np.arange(len(keys))
    w = 0.34

    b1 = ax.bar(x - w / 2, tt, w, color=BLUE, edgecolor='none',
                label='Autotransplantation', zorder=3)
    b2 = ax.bar(x + w / 2, tc, w, color=TEAL, edgecolor='none',
                label='No autotransplantation', zorder=3)

    for b, n in zip(list(b1) + list(b2), ns + ns):
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.2,
                'n=%d' % n, ha='center', va='bottom', fontsize=6, color=GREY)

    ax.axhline(70, color=ORANGE, linestyle='--', linewidth=0.9, zorder=2,
               label='70% good-recovery threshold')

    ax.set_xticks(x)
    ax.set_xticklabels(labs, rotation=45, ha='right', rotation_mode='anchor')
    ax.set_ylabel('PTH recovery rate (%)')
    ax.set_ylim(0, 112)
    style_axes(ax, grid_axis='y')
    ax.legend(frameon=False, loc='upper right', fontsize=7,
              handletextpad=0.4, borderpad=0.2)


# ============================================================
# 6. Panel D — 低 PTH 发生率
# ============================================================
def draw_d(ax):
    keys = ['POD1', '2M', '6M']
    labs = ['1 day', '2 months', '6 months']
    pt = [N['low_pth'][k]['pct_t'] for k in keys]
    pc = [N['low_pth'][k]['pct_c'] for k in keys]
    ps = [N['low_pth'][k]['p_mcnemar_exact'] for k in keys]
    x = np.arange(len(keys))
    w = 0.34

    b1 = ax.bar(x - w / 2, pt, w, color=BLUE, edgecolor='none',
                label='Autotransplantation', zorder=3)
    b2 = ax.bar(x + w / 2, pc, w, color=TEAL, edgecolor='none',
                label='No autotransplantation', zorder=3)

    for i, (p, bb1, bb2) in enumerate(zip(ps, b1, b2)):
        top = max(bb1.get_height(), bb2.get_height())
        if p < 0.001:
            star, col, fs = '***', BRICK, 10
        elif p < 0.01:
            star, col, fs = '**', BRICK, 10
        elif p < 0.05:
            star, col, fs = '*', BRICK, 10
        else:
            star, col, fs = 'ns', GREY, 7
        ax.text(i, top + 1.0, star, ha='center', va='bottom',
                fontsize=fs, color=col)

    ax.set_xticks(x)
    ax.set_xticklabels(labs, rotation=45, ha='right', rotation_mode='anchor')
    ax.set_ylabel('Low PTH incidence (<1.6 pg ml-1, %)')
    ax.set_ylim(0, 25)
    style_axes(ax, grid_axis='y')
    ax.legend(frameon=False, loc='upper right', fontsize=7,
              handletextpad=0.4, borderpad=0.2)


# ============================================================
# 7. Panel E — 探索性亚组森林图
# ============================================================
def subgroup_stats():
    """各亚组 POD1 均值差、95%CI 与配对数。

    数值来源：analysis/authoritative_numbers.json 的 subgroup 段
    （与正文、表格同源，由 12_authoritative_numbers.py 生成）。
    """
    st = []
    full = N['pth']['POD1']
    st.append(dict(label='Full cohort', n=full['n'], diff=full['mean_diff'],
                   lo=full['ci_lo'], hi=full['ci_hi'],
                   p=full['p_boot'], sig=full['p_boot'] < 0.05))

    for key, en in [('lobectomy_only', 'Lobectomy only'),
                    ('central_nodes_ge10', 'Central nodes >=10')]:
        g = N['subgroup'][key]['POD1']
        st.append(dict(label=en, n=g['n'], diff=g['mean_diff'],
                       lo=g['ci_lo'], hi=g['ci_hi'],
                       p=g['p_boot'], sig=g['p_boot'] < 0.05))
    return st


def draw_e(ax):
    st = subgroup_stats()
    y = np.arange(len(st))[::-1]
    for yi, s in zip(y, st):
        col = BRICK if s['sig'] else GREY
        mk = 'o' if s['sig'] else 's'
        ax.plot([s['lo'], s['hi']], [yi, yi], color=col, linewidth=1.1, zorder=2)
        ax.scatter([s['diff']], [yi], s=34, marker=mk, color=col,
                   edgecolors='none', zorder=3)
    ax.axvline(0, color=GREY, linewidth=0.7, zorder=1)
    ax.set_yticks(y)
    ax.set_yticklabels(['%s\n(n=%d pairs)' % (s['label'], s['n'])
                        for s in st], fontsize=7)
    ax.set_ylim(-0.6, len(st) - 0.4)
    ax.set_xlabel('Mean difference in POD1 PTH (pg ml-1)\n'
                  'Autotransplantation minus control')
    lo_min = min(s['lo'] for s in st)
    hi_max = max(s['hi'] for s in st)
    ax.set_xlim(lo_min - 0.12, hi_max + 0.12)
    style_axes(ax, grid_axis='x')


# ============================================================
# 8. 导出独立子图
# ============================================================
PANELS = [
    ('panel_A', draw_a, (4.4, 5.0)),
    ('panel_B', draw_b, (4.4, 3.4)),
    ('panel_C', draw_c, (4.4, 3.2)),
    ('panel_D', draw_d, (4.4, 3.2)),
    ('panel_E', draw_e, (4.6, 2.8)),
]


def export_panels():
    for name, fn, size in PANELS:
        fig, ax = plt.subplots(figsize=size)
        fn(ax)
        save_fig(fig,
                 os.path.join(PANEL_DIR, name + '.png'),
                 os.path.join(PANEL_DIR, name + '.pdf'))
        print('  [panel] %s  (%.1f x %.1f cm)' % (name, size[0], size[1]))


# ============================================================
# 9. 组合图（2 行 × 3 列，A–E 编号，末格留空）
# ============================================================
def build_combined():
    """组合图布局：A（Love plot，纵向较高）跨双行置左；
    B/C/D/E 以 2×2 排列于右侧。编号按阅读顺序 A→E，
    仅在组合图中添加，独立子图内部不含编号。
    """
    letters = ['A', 'B', 'C', 'D', 'E']
    fns = [p[1] for p in PANELS]

    fig = plt.figure(figsize=(12.0, 7.6))
    gs = fig.add_gridspec(2, 3,
                           left=0.062, right=0.988, top=0.950, bottom=0.085,
                           wspace=0.36, hspace=0.46,
                           width_ratios=[1.06, 1.0, 1.0],
                           height_ratios=[1.0, 0.92])

    # A：跨双行
    axA = fig.add_subplot(gs[:, 0])
    # B / C：上排；D / E：下排
    axB = fig.add_subplot(gs[0, 1])
    axC = fig.add_subplot(gs[0, 2])
    axD = fig.add_subplot(gs[1, 1])
    axE = fig.add_subplot(gs[1, 2])

    axes = [axA, axB, axC, axD, axE]
    for ax, fn in zip(axes, fns):
        fn(ax)

    # 面板编号：Arial Bold 10 pt，深灰色，位于各子图左上角预留区
    for ax, L in zip(axes, letters):
        ax.text(-0.19, 1.045, L, transform=ax.transAxes,
                fontsize=10, fontweight='bold', color='#333333',
                ha='left', va='bottom', clip_on=False)

    png = os.path.join(COMBINED_DIR, 'Figure_1.png')
    pdf = os.path.join(COMBINED_DIR, 'Figure_1.pdf')
    save_fig(fig, png, pdf)
    print('  [combined] Figure_1.pdf / Figure_1.png  (A 跨双行 + B-E 2x2)')
    return png, pdf


# ============================================================
# 10. 主流程
# ============================================================
if __name__ == '__main__':
    print('=== Nature 风格图件重绘 ===')
    print('Arial 可用: %s' % ARIAL_AVAILABLE)
    print('matplotlib %s | numpy %s | pandas %s | scipy %s'
          % (matplotlib.__version__, np.__version__,
             pd.__version__, scipy.__version__))
    print('数据来源: analysis/matched_final.csv + analysis/authoritative_numbers.json')
    print()
    export_panels()
    print()
    build_combined()
    print()
    if MISSING_LABELS:
        raise RuntimeError('存在未映射英文标签的协变量（图中会出现缺字方框）：%s'
                           % MISSING_LABELS)
    print('标签映射检查：全部协变量均已映射为英文 ✓')
    print('独立子图: %s' % PANEL_DIR)
    print('组合图  : %s' % COMBINED_DIR)
