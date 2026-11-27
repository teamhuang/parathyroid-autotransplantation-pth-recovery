"""
补充材料生成脚本（Supplementary Material）
=============================================
依据《手稿和补充材料处理》提示词：
  第5条  补充图与补充表（三线表）放入补充文件，输出为 docx
  第11条 补充文件只包含补充表格和补充图片，去除 note

补充材料内容：
  补充表 S1  患者筛选流程（队列构成与排除原因）
  补充表 S2  倾向性评分模型协变量与建模集构成
  补充表 S3  完整 PTH 配对比较（含 Wilcoxon 与 Cohen's d）
  补充表 S4  完整恢复率与良好恢复率配对比较
  补充表 S5  低 PTH 发生率配对比较（McNemar 精确检验）
  补充表 S6  亚组分析完整结果
  补充表 S7  多重比较校正（Holm-Bonferroni）明细
  补充表 S8  未测量混杂与6个月极端值敏感性分析
  补充表 S9  失访与脱落偏倚分析
  补充表 S10 有替换匹配的稳健统计推断复核
  补充表 S11 进阶推断分析（GEE双聚类、亚组交互、稳健位置与失访校正）
  补充图 S1  患者筛选流程图

输出：甲状旁腺自体移植_论文_补充材料.docx
"""
import os
import sys
import json

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from paths import (ANALYSIS_DIR, REPO_ROOT, NUMBERS_JSON, MATCHED_CSV,
                   PREPARED_CSV, FIG_ROOT)

# ---- 复用主稿的 Word 排版函数 ----
import importlib.util
_spec = importlib.util.spec_from_file_location(
    'manuscript_builder', os.path.join(HERE, '10_create_docx_windows.py'))
_m = importlib.util.module_from_spec(_spec)
# 主稿脚本在 import 时即执行完整生成流程，此处仅复用其排版辅助函数。
# 为避免重复生成主稿，改为内联实现所需的最小排版工具。

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

N = json.load(open(NUMBERS_JSON, encoding='utf-8'))
ROBUST = N.get('replacement_robust', {})
_ADV_PATH = os.path.join(ANALYSIS_DIR, 'advanced_inference.json')
ADV = json.load(open(_ADV_PATH, encoding='utf-8')) if os.path.exists(_ADV_PATH) else {}

DATA_DIR = os.path.join(REPO_ROOT, 'data')
SUPP_DIR = os.path.join(FIG_ROOT, 'supplementary')
os.makedirs(SUPP_DIR, exist_ok=True)
OUTPUT = os.path.join(REPO_ROOT, '甲状旁腺自体移植_论文_补充材料.docx')


# ============================================================
# 排版工具（与主稿一致：宋体/黑体、三线表、页面 A4）
# ============================================================
def set_cn_font(run, font_name='宋体', size=Pt(10.5)):
    run.font.name = font_name
    run.font.size = size
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), font_name)
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)


def add_heading_cn(doc, text, level=1):
    p = doc.add_paragraph()
    sizes = {1: Pt(14), 2: Pt(12), 3: Pt(10.5)}
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.bold = True
    run.font.size = sizes.get(level, Pt(10.5))
    set_cn_font(run, '黑体', run.font.size)
    return p


def add_body(doc, text, indent=False, size=Pt(9)):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.space_after = Pt(3)
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.74)
    run = p.add_run(text)
    run.font.size = size
    set_cn_font(run, '宋体', size)
    return p


def _set_cell_borders(cell, top=None, bottom=None):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn('w:tcBorders'))
    if borders is None:
        borders = OxmlElement('w:tcBorders')
        tcPr.append(borders)
    for tag, sz in (('w:top', top), ('w:bottom', bottom)):
        if sz is None:
            continue
        el = borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            borders.append(el)
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), str(int(sz * 8)))
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), '000000')


def _clear_cell_borders(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn('w:tcBorders'))
    if borders is None:
        borders = OxmlElement('w:tcBorders')
        tcPr.append(borders)
    for tag in ('w:top', 'w:bottom', 'w:left', 'w:right',
                'w:insideH', 'w:insideV'):
        el = borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            borders.append(el)
        el.set(qn('w:val'), 'nil')


def _set_table_no_borders(table):
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn('w:tblBorders'))
    if borders is None:
        borders = OxmlElement('w:tblBorders')
        tblPr.append(borders)
    for tag in ('w:top', 'w:left', 'w:bottom', 'w:right',
                'w:insideH', 'w:insideV'):
        el = borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            borders.append(el)
        el.set(qn('w:val'), 'nil')
        el.set(qn('w:sz'), '0')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), 'auto')


def add_table(doc, headers, rows, table_num, table_title):
    """三线表；按提示词第 11 条不附加 note。"""
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(3)
    run = p_title.add_run('补充表 S%d  %s' % (table_num, table_title))
    run.bold = True
    run.font.size = Pt(9)
    set_cn_font(run, '黑体', Pt(9))

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = None
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    _set_table_no_borders(table)

    for r_idx in range(1 + len(rows)):
        for c_idx in range(len(headers)):
            _clear_cell_borders(table.rows[r_idx].cells[c_idx])

    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(2)
        run = p.add_run(h)
        run.bold = True
        run.font.size = Pt(8)
        set_cn_font(run, '黑体', Pt(8))
        _set_cell_borders(cell, top=1.5, bottom=0.75)

    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            cell = table.rows[r_idx + 1].cells[c_idx]
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(2)
            run = p.add_run(str(val))
            run.font.size = Pt(8)
            set_cn_font(run, '宋体', Pt(8))
            if r_idx == len(rows) - 1:
                _set_cell_borders(cell, bottom=1.5)
    return table


def p_fmt(p):
    if p is None:
        return '—'
    if p < 0.001:
        return '<0.001'
    return '%.3f' % p


def ci(lo, hi, d=2):
    return '%.2f～%.2f' % (lo, hi)


# ============================================================
# 补充图 S1：患者筛选流程图
# ============================================================
def make_flowchart():
    """患者筛选流程图（英文标签，Nature 风格，纵向主干 + 右侧分支）。"""
    try:
        font_manager.findfont('Arial', fallback_to_default=False)
        plt.rcParams['font.family'] = 'Arial'
    except Exception:
        plt.rcParams['font.family'] = 'DejaVu Sans'
    plt.rcParams['pdf.fonttype'] = 42
    plt.rcParams['ps.fonttype'] = 42
    plt.rcParams['axes.unicode_minus'] = False

    BLUE = '#1F4E79'
    GREY = '#4D4D4D'
    ORANGE = '#E8A33D'

    C = N['cohort']
    A = N['attrition']

    fig, ax = plt.subplots(figsize=(5.2, 8.0))
    ax.set_xlim(0, 13.4)
    ax.set_ylim(0, 16.4)
    ax.axis('off')

    MAIN_X = 4.20         # 主干中心 x
    MAIN_W = 8.70         # 主干框宽
    BR_X = 10.90          # 右侧分支中心 x
    BR_W = 4.00           # 右侧分支框宽

    def box(x, y, w, h, text, fc='#FFFFFF', ec=BLUE, fs=7.0, bold=False,
            tc='black'):
        ax.add_patch(plt.Rectangle((x - w / 2, y - h / 2), w, h,
                                   facecolor=fc, edgecolor=ec, linewidth=0.9,
                                   zorder=2))
        ax.text(x, y, text, ha='center', va='center', fontsize=fs,
                color=tc, zorder=3,
                fontweight='bold' if bold else 'normal', linespacing=1.45)

    def arrow(x1, y1, x2, y2):
        ax.annotate('', xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle='-|>', color=GREY,
                                    linewidth=0.8, shrinkA=0, shrinkB=0),
                    zorder=1)

    def branch(y_from, text):
        """从主干框右侧引出到右侧排除框。框高随行数自适应。"""
        n_lines = text.count('\n') + 1
        h = 0.42 * n_lines + 0.30
        y_to = y_from - 1.15
        arrow(MAIN_X + MAIN_W / 2, y_from, BR_X - BR_W / 2, y_to + h / 2 - 0.10)
        box(BR_X, y_to, BR_W, h, text, fc='#FBF7F0', ec=ORANGE, fs=6.5)

    # 1. 原始记录
    box(MAIN_X, 15.5, MAIN_W, 1.15,
        'Patients undergoing endoscopic thyroidectomy\n'
        'at our institution, Dec 2024 – Dec 2025\n(n = %d)' % C['raw_rows'],
        fc='#F2F6FA', bold=True)
    arrow(MAIN_X, 14.92, MAIN_X, 14.18)

    # 2. 纳入队列
    box(MAIN_X, 13.5, MAIN_W, 1.15,
        'Records with complete preoperative PTH and\n'
        'postoperative day-1 PTH\n(n = %d)' % C['eligible_rows'])
    branch(13.5, 'Excluded\n(n = %d)' % (C['raw_rows'] - C['eligible_rows']))
    arrow(MAIN_X, 12.92, MAIN_X, 12.18)

    # 3. PS 可分析集
    box(MAIN_X, 11.5, MAIN_W, 1.15,
        'Complete propensity-score covariates (n = %d)\n'
        'autotransplantation %d, no autotransplantation %d'
        % (C['ps_analytic_rows'], C['ps_analytic_treated'],
           C['ps_analytic_control']), fs=6.6)
    branch(11.5, 'Excluded\n(n = %d)\nmissing\n%s'
           % (C['excluded_missing_covariate'], C['missing_covariate_var']))
    arrow(MAIN_X, 10.92, MAIN_X, 10.18)

    # 4. 匹配
    box(MAIN_X, 9.5, MAIN_W, 1.15,
        '1:1 propensity-score matching with replacement\n'
        '(caliper = 0.2 x SD of the propensity score)\n'
        'Unified matched cohort: %d matched pairs' % C['matched_pairs'],
        fc='#F2F6FA', fs=6.8)
    arrow(MAIN_X, 8.92, MAIN_X, 8.18)

    # 5. 统一队列
    box(MAIN_X, 7.5, MAIN_W, 1.15,
        'Unified matched cohort analysed at all time points\n'
        '(n = %d pairs; %d distinct control patients)'
        % (C['matched_pairs'], C['control_individuals']), fs=6.8)
    arrow(MAIN_X, 6.92, MAIN_X, 6.18)

    # 6. 各时点可评价配对数（横向并列，避免连线交叉）
    labels = [('1 day', N['pth']['POD1']['n']),
              ('2 weeks', N['pth']['2W']['n']),
              ('2 months', N['pth']['2M']['n']),
              ('6 months', N['pth']['6M']['n'])]
    box_w, box_h = 2.2, 1.05
    gap = 0.22
    total_w = len(labels) * box_w + (len(labels) - 1) * gap
    ROW_CX = 4.80# 四个时点框整体中心
    x0 = ROW_CX - total_w / 2 + box_w / 2
    for i, (lab, n) in enumerate(labels):
        x = x0 + i * (box_w + gap)
        # 从主干引出分支线
        ax.plot([MAIN_X, x], [6.18, 5.78], color=GREY, linewidth=0.8, zorder=1)
        ax.annotate('', xy=(x, 5.78), xytext=(x, 5.78),
                    arrowprops=dict(arrowstyle='-|>', color=GREY,
                                    linewidth=0.8), zorder=1)
        box(x, 5.22, box_w, box_h, '%s\n(n = %d pairs)' % (lab, n),
            fc='white', ec=GREY, fs=7)

    # 7. 失访框
    box(MAIN_X, 3.55, MAIN_W, 1.30,
        'Follow-up at 6 months: completed %d (%.1f%%), lost %d\n'
        'tumour diameter SMD %+.3f\npreoperative PTH SMD %+.3f'
        % (A['completed_6m'], A['pct_completed'], A['lost_6m'],
           A['smd_tumor'], A['smd_pth']),
        fc='#FBF7F0', ec=ORANGE, fs=6.5)

    # 各时点到失访框的引线（仅示意）
    arrow(MAIN_X, 4.62, MAIN_X, 4.20)

    # 底部说明
    ax.text(MAIN_X, 2.3,
            'All time points are evaluated within the same unified matched\n'
            'cohort; pairwise comparisons are aligned on the matched-pair\n'
            'identifier.',
            ha='center', va='center', fontsize=7, color=GREY,
            linespacing=1.45)

    png = os.path.join(SUPP_DIR, 'supplementary_figure_S1.png')
    pdf = os.path.join(SUPP_DIR, 'supplementary_figure_S1.pdf')
    fig.savefig(png, dpi=600, bbox_inches='tight', pad_inches=0.02,
                facecolor='white')
    fig.savefig(pdf, format='pdf', bbox_inches='tight', pad_inches=0.02,
                facecolor='white')
    plt.close(fig)
    print('  [补充图 S1] 患者筛选流程图')
    return png, pdf


# ============================================================
# 补充表数据
# ============================================================
def build_tables():
    C = N['cohort']
    A = N['attrition']
    out = []

    # S1 队列构成
    s1_rows = [
        ['原始病历记录', str(C['raw_rows']), '—'],
        ['排除：术前PTH或术后第1天PTH缺失',
         str(C['raw_rows'] - C['eligible_rows']), '排除'],
        ['研究纳入队列', str(C['eligible_rows']), '—'],
        ['　├ 移植组（自体移植）', str(C['eligible_treated']), '—'],
        ['　└ 对照组（未移植）', str(C['eligible_control']), '—'],
        ['排除：倾向性评分协变量缺失（术前血钙）',
         str(C['excluded_missing_covariate']), '排除'],
        ['倾向性评分建模可分析集', str(C['ps_analytic_rows']), '—'],
        ['　├ 移植组', str(C['ps_analytic_treated']), '—'],
        ['　└ 对照组', str(C['ps_analytic_control']), '—'],
        ['统一匹配队列（匹配对数）', str(C['matched_pairs']), '—'],
        ['　├ 移植组行数', str(C['matched_pairs']), '—'],
        ['　└ 对照组行数', str(C['control_rows']), '—'],
        ['对照独立个体数', str(C['control_individuals']), '—'],
        ['　├ 被重复使用的对照个体数', str(C['n_reused_controls']), '—'],
        ['　└ 平均复用次数', '%.2f' % C['mean_reuse'], '—'],
        ['　└ 单例最大复用次数', str(C['max_reuse']), '—'],
    ]
    out.append((['筛选步骤', '例数/对数', '备注'], s1_rows, 1,
                '患者筛选流程与队列构成'))

    # S2 PS 协变量
    s2_rows = [
        ['年龄（岁）', '连续变量', '标准化后纳入', '0'],
        ['性别（女）', '二分类', '0/1', '0'],
        ['肿瘤直径（cm）', '连续变量', '标准化后纳入', '0'],
        ['T分期', '序变量', '有序编码', '0'],
        ['N分期', '序变量', '有序编码', '0'],
        ['中央区淋巴结清扫数', '连续变量', '标准化后纳入', '0'],
        ['中央区淋巴结转移', '二分类', '0/1', '0'],
        ['侧颈淋巴结清扫', '二分类', '0/1', '0'],
        ['全甲状腺切除', '二分类', '0/1', '0'],
        ['术前PTH（pg/mL）', '连续变量', '标准化后纳入', '0'],
        ['术前血钙（mmol/L）', '连续变量', '标准化后纳入',
         str(C['excluded_missing_covariate'])],
    ]
    out.append((['协变量', '变量类型', '编码方式', '缺失例数'], s2_rows, 2,
                '倾向性评分模型的11个协变量'))

    # S3 PTH 配对比较
    AGREE = N['method_agreement']
    s3_rows = []
    for key, lab in [('POD1', '术后第1天'), ('2W', '术后2周'),
                     ('2M', '术后2个月'), ('6M', '术后6个月')]:
        d = N['pth'][key]
        ag = AGREE.get(key, {})
        s3_rows.append([
            lab, str(d['n']),
            '%s±%.2f' % (d['sd_t_display'].split('±')[0],
                          float(d['sd_t_display'].split('±')[1])),
            '%s±%.2f' % (d['sd_c_display'].split('±')[0],
                          float(d['sd_c_display'].split('±')[1])),
            '%+.3f' % d['mean_diff'], ci(d['ci_lo'], d['ci_hi'], 3),
            p_fmt(d['p_boot']), p_fmt(d['p_wilcoxon']),
            p_fmt(ag.get('p_ttest')), '%.3f' % d['cohens_d'],
            '%.2e' % d['shapiro_p'],
            '是' if ag.get('conclusions_agree', True) else '否'])
    out.append((['时间点', '可评价配对数', '移植组PTH（pg/mL）',
                 '对照组PTH（pg/mL）', '均值差', 'Bootstrap 95%CI',
                 'Bootstrap P值', 'Wilcoxon P值', '配对t检验P值', "Cohen's d",
                 'Shapiro-Wilk P值', '三方法结论一致'], s3_rows, 3,
                '各时间点PTH水平的完整配对比较结果'))

    # S4 恢复率与良好恢复率
    s4_rows = []
    for key, lab in [('POD1', '术后第1天'), ('2M', '术后2个月'),
                     ('6M', '术后6个月')]:
        d = N['recovery_ratio'][key]
        g = N['good_recovery'][key]
        s4_rows.append([
            lab, str(d['n']), '%.1f' % d['mean_t'], '%.1f' % d['mean_c'],
            '%+.1f' % d['mean_diff'], ci(d['ci_lo'], d['ci_hi'], 1),
            p_fmt(d['p_boot']), p_fmt(d['p_wilcoxon']),
            '%.3f' % d['cohens_d']])
        s4_rows.append([
            lab + '（良好恢复率，≥70%）', str(g['n']),
            '%.1f' % g['pct_t'], '%.1f' % g['pct_c'],
            '%+.1f' % (g['pct_t'] - g['pct_c']),
            ci(g['ci_lo'], g['ci_hi'], 1),
            p_fmt(g['p_mcnemar_exact']), p_fmt(g['p_boot']), '—'])
    out.append((['时间点', '可评价配对数', '移植组（%）', '对照组（%）',
                 '差值（百分点）', '95%CI', 'P值', 'Bootstrap P值',
                 "Cohen's d"], s4_rows, 4,
                'PTH恢复率与良好恢复率的完整配对比较结果'))

    # S5 低 PTH 发生率
    s5_rows = []
    for key, lab in [('POD1', '术后第1天'), ('2M', '术后2个月'),
                     ('6M', '术后6个月')]:
        d = N['low_pth'][key]
        s5_rows.append([
            lab, str(d['n']), str(d['n_t']), str(d['n_c']),
            '%.1f' % d['pct_t'], '%.1f' % d['pct_c'],
            '%+.1f' % (d['pct_t'] - d['pct_c']),
            ci(d['ci_lo'], d['ci_hi'], 1),
            str(d['b']), str(d['c']),
            p_fmt(d['p_mcnemar_exact']), p_fmt(d['p_boot'])])
    out.append((['时间点', '可评价配对数', '移植组例数', '对照组例数',
                 '移植组（%）', '对照组（%）', '差值（百分点）', '95%CI',
                 '不一致对b', '不一致对c', 'McNemar精确P值', 'Bootstrap P值'],
                s5_rows, 5, '低PTH发生率的完整配对比较结果'))

    # S6 亚组分析
    s6_rows = []
    for key, en in [('lobectomy_only', '单侧甲状腺切除'),
                    ('central_nodes_ge10', '中央区淋巴结清扫≥10枚')]:
        g = N['subgroup'][key]
        for tp, lab in [('POD1', '术后第1天'), ('2M', '术后2个月'),
                        ('6M', '术后6个月')]:
            if tp not in g:
                continue
            d = g[tp]
            ag = N['subgroup_method_agreement'].get(key, {}).get(tp, {})
            s6_rows.append([
                en, lab, str(d['n']), '%.2f' % d['mean_t'],
                '%.2f' % d['mean_c'], '%+.3f' % d['mean_diff'],
                ci(d['ci_lo'], d['ci_hi'], 3), p_fmt(d['p_boot']),
                p_fmt(d['p_wilcoxon']), p_fmt(ag.get('p_ttest')),
                '%.3f' % d['cohens_d'],
                '是' if ag.get('conclusions_agree', True) else '否'])
        if '6M_recovery' in g:
            r = g['6M_recovery']
            s6_rows.append([
                en, '6个月恢复率（%）', str(r['n']), '%.1f' % r['mean_t'],
                '%.1f' % r['mean_c'], '%+.1f' % r['mean_diff'],
                ci(r['ci_lo'], r['ci_hi'], 1), p_fmt(r['p_boot']), '—', '—', '—', '—'])
    s6_rows.append([
        '全队列', '术后第1天', str(N['pth']['POD1']['n']),
        '%.2f' % N['pth']['POD1']['mean_t'], '%.2f' % N['pth']['POD1']['mean_c'],
        '%+.3f' % N['pth']['POD1']['mean_diff'],
        ci(N['pth']['POD1']['ci_lo'], N['pth']['POD1']['ci_hi'], 3),
        p_fmt(N['pth']['POD1']['p_boot']),
        p_fmt(N['pth']['POD1']['p_wilcoxon']),
        p_fmt(N['method_agreement']['POD1']['p_ttest']),
        '%.3f' % N['pth']['POD1']['cohens_d'],
        '是' if N['method_agreement']['POD1']['conclusions_agree'] else '否'])
    out.append((['亚组', '时间点', '可评价配对数', '移植组', '对照组',
                 '差值', 'Bootstrap 95%CI', 'Bootstrap P值', 'Wilcoxon P值',
                 '配对t检验P值', "Cohen's d", '三方法结论一致'],
                s6_rows, 6, '探索性亚组分析完整结果'))

    # S7 Holm 校正明细
    s7_rows = []
    family = N['holm_family']
    raw = {
        'PTH POD1': N['pth']['POD1']['p_boot'],
        '恢复率 POD1': N['recovery_ratio']['POD1']['p_boot'],
        'PTH 2W': N['pth']['2W']['p_boot'],
        'PTH 2M': N['pth']['2M']['p_boot'],
        '恢复率 6M': N['recovery_ratio']['6M']['p_boot'],
        'PTH 6M': N['pth']['6M']['p_boot'],
        '恢复率 2M': N['recovery_ratio']['2M']['p_boot'],
    }
    for name in family:
        pv = N['holm'].get(name)
        # 注意：P=0.0 是有效值，不可写 (pv or 1)，否则 0.0 被当作假值 → 误判不显著
        sig = '是' if (pv is not None and pv < 0.05) else '否'
        s7_rows.append([name, p_fmt(raw.get(name)),
                        p_fmt(pv), sig])
    out.append((['比较项目', '未校正P值', 'Holm-Bonferroni校正后P值',
                 '校正后是否显著'], s7_rows, 7,
                '多重比较校正明细（Holm-Bonferroni，家族含7项检验）'))

    # S8 6个月极端值敏感性 + E-value
    ex = N['sensitivity_6m_outlier']
    EV = N['e_value']
    m_with = ex['three_methods_with_outlier']
    m_ex = ex['three_methods_excluding_outlier']
    s8_rows = [
        ['6个月PTH（含极端值，n=%d）' % m_with['n'], str(m_with['n']),
         '%.3f' % ex['mean_t_with'], '%+.3f' % m_with['mean_diff'],
         ci(m_with['ci_lo'], m_with['ci_hi'], 3),
         p_fmt(m_with['p_boot']), p_fmt(m_with['p_wilcoxon']), p_fmt(m_with['p_ttest']),
         '是' if m_with['conclusions_agree'] else '否'],
        ['6个月PTH（剔除极端值，n=%d）' % m_ex['n'], str(m_ex['n']),
         '%.3f' % ex['mean_t_ex'], '%+.3f' % m_ex['mean_diff'],
         ci(m_ex['ci_lo'], m_ex['ci_hi'], 3),
         p_fmt(m_ex['p_boot']), p_fmt(m_ex['p_wilcoxon']), p_fmt(m_ex['p_ttest']),
         '是' if m_ex['conclusions_agree'] else '否'],
        ['极端值病例（术后6月PTH=%.1f pg/mL，术前%.1f pg/mL）'
         % (ex['outlier_value'], ex['outlier_preop']),
         '1', '%.3f' % ex['outlier_value'], '—', '—', '—', '—', '—', '—'],
        ['配对差值方向（剔除极端值后：正差/负差/零）', '—', '—', '—', '—', '—', '—', '—',
         '%d / %d / %d' % (m_ex['n_positive'], m_ex['n_negative'], m_ex['n_zero'])],
        ['E-value（基于POD1效应，Cohen d=%.3f）' % EV['cohens_d'],
         '—', '—', '—', '—', '—', '—', '—', '%.3f' % EV['e_value']],
        ['Rosenbaum Γ 边界（效应消失时点）', '—', '—', '—', '—', '—', '—', '—', '1.7'],
    ]
    out.append((['分析', '例数', '移植组均值', '差值', 'Bootstrap 95%CI',
                 'Bootstrap P值', 'Wilcoxon P值', '配对t检验P值', '方法间结论一致/备注'],
                s8_rows, 8,
                '未测量混杂敏感性与6个月极端值敏感性分析（含三方法并列）'))

    # S9 失访分析（区分"组内随访率"与"完成者中的组别构成比"两种口径）
    s9_rows = [
        ['总例数', str(A['total']), '—', '—'],
        ['完成6个月随访', str(A['completed_6m']), '—',
         '%.1f%%' % A['pct_completed']],
        ['失访（未完成6个月随访）', str(A['lost_6m']), '—',
         '%.1f%%' % (100 - A['pct_completed'])],
        ['—组内随访率（分母为各组总例数）—', '—', '—', '—'],
        ['移植组', '%d / %d' % (A['treated_completed'], A['treated_total']),
         '%d / %d' % (A['treated_lost'], A['treated_total']),
         '完成%.1f%% / 失访%.1f%%' % (
             A['treated_completion_rate'], A['treated_loss_rate'])],
        ['对照组', '%d / %d' % (A['control_completed'], A['control_total']),
         '%d / %d' % (A['control_lost'], A['control_total']),
         '完成%.1f%% / 失访%.1f%%' % (
             A['control_completion_rate'], A['control_loss_rate'])],
        ['—完成随访者中的组别构成比（非随访率）—', '—', '—', '—'],
        ['移植组占比', '—', '—', '%.1f%%' % A['composition_treated_pct']],
        ['对照组占比', '—', '—', '%.1f%%' % A['composition_control_pct']],
        ['—完成随访者与失访者的基线比较—', '—', '—', '—'],
        ['肿瘤直径（cm）', '—', '—',
         '%.3f vs %.3f' % (A['tumor_diameter_fu'], A['tumor_diameter_lf'])],
        ['肿瘤直径 SMD', '—', '—', '%+.3f' % A['smd_tumor']],
        ['术前PTH（pg/mL）', '—', '—',
         '%.3f vs %.3f' % (A['pth_preop_fu'], A['pth_preop_lf'])],
        ['术前PTH SMD', '—', '—', '%+.3f' % A['smd_pth']],
    ]
    out.append((['项目', '完成随访/组内总数', '失访/组内总数', '数值'],
                s9_rows, 9, '失访与脱落偏倚分析（含组内随访率与构成比两种口径）'))

    # S10 有替换匹配的稳健推断复核
    s10_rows = []
    for tp, lab in [('POD1', '术后第1天'), ('2W', '术后2周'),
                    ('2M', '术后2个月'), ('6M', '术后6个月')]:
        v = ROBUST.get(tp)
        if not v:
            continue
        s10_rows.append([
            lab, str(v['n']), str(v['n_independent_controls']),
            '%+.3f' % v['mean_diff'],
            ci(v['naive_pair_boot']['ci_lo'], v['naive_pair_boot']['ci_hi'], 3),
            p_fmt(v['naive_pair_boot']['p']),
            ci(v['cluster_boot_ctrl']['ci_lo'], v['cluster_boot_ctrl']['ci_hi'], 3),
            p_fmt(v['cluster_boot_ctrl']['p']),
            ci(v['cr1_ctrl']['ci_lo'], v['cr1_ctrl']['ci_hi'], 3),
            p_fmt(v['cr1_ctrl']['p']),
            ci(v['cr1_twoway']['ci_lo'], v['cr1_twoway']['ci_hi'], 3),
            p_fmt(v['cr1_twoway']['p']),
            p_fmt(v['wilcoxon']['naive_pair_p']),
            p_fmt(v['wilcoxon']['cluster_level_p']),
            '%.2f' % v['se_inflation']['cr1_ctrl_vs_naive'],
        ])
    out.append((['时间点', '匹配对数', '独立对照数', '均值差',
                 '常规Bootstrap 95%CI', '常规Bootstrap P值',
                 '聚类Bootstrap 95%CI', '聚类Bootstrap P值',
                 'CR1对照聚类 95%CI', 'CR1对照聚类 P值',
                 'CR1双向聚类 95%CI', 'CR1双向聚类 P值',
                 '配对Wilcoxon P值', '聚类Wilcoxon P值', 'SE膨胀倍数'],
                s10_rows, 10, '有替换匹配的稳健统计推断复核'))

    # S11 进阶推断：GEE 双聚类、亚组交互、稳健位置、IPCW、PS重叠
    s11_rows = []
    gp = ADV.get('gee_full', {}).get('pair_cluster', {})
    gpat = ADV.get('gee_full', {}).get('patient_cluster', {})
    s11_rows.append(['GEE 整体交互（聚类=匹配对）', str(gp.get('n_clusters', '—')),
                     'Wald χ²=%.3f' % gp['overall_interaction_wald']['chi2'],
                     p_fmt(gp['overall_interaction_wald']['p']),
                     '自由度4；交换相关结构'])
    s11_rows.append(['GEE 整体交互（聚类=患者个体）', str(gpat.get('n_clusters', '—')),
                     'Wald χ²=%.3f' % gpat['overall_interaction_wald']['chi2'],
                     p_fmt(gpat['overall_interaction_wald']['p']),
                     '自由度4；保留重复使用相关结构'])
    for si in ADV.get('subgroup_interaction', []):
        s11_rows.append(['亚组交互：%s' % si['subgroup'],
                         '%d vs %d' % (si['n_sub'], si['n_rest']),
                         'β=%+.3f' % si['interaction_beta'],
                         p_fmt(si['interaction_p']),
                         'POD1差值的亚组间交互（探索性）'])
    for key, lab in [('with_outlier', '6M稳健位置（含极端值）'),
                     ('excluding_outlier', '6M稳健位置（剔除极端值）')]:
        v = ADV.get('robust_location_6m', {}).get(key)
        if not v:
            continue
        s11_rows.append([lab, str(v['n']),
                         '中位数=%+.3f，HL=%+.3f' % (v['median'], v['hodges_lehmann']),
                         p_fmt(v['sign_test_p']),
                         'IQR[%.3f,%.3f]；中位数95%%CI[%.3f,%.3f]'
                         % (v['q1'], v['q3'], v['bootstrap_median_ci'][0],
                            v['bootstrap_median_ci'][1])])
    ip = ADV.get('ipcw_6m', {})
    if ip:
        s11_rows.append(['IPCW（6个月失访校正）', str(ip['n']),
                         '%+.3f → %+.3f' % (ip['unweighted_diff'],
                                            ip['ipcw_weighted_diff']),
                         p_fmt(ip['ipcw_p']),
                         'IPCW 95%%CI[%.3f,%.3f]' % (ip['ipcw_ci'][0],
                                                     ip['ipcw_ci'][1])])
    ov = ADV.get('ps_overlap', {})
    if ov:
        s11_rows.append(['PS 分布重叠', '—',
                         '重叠系数=%.3f' % ov['overlap_coefficient'],
                         '—',
                         '共同支持区间[%.4f,%.4f]；治疗组覆盖%.1f%%，对照组覆盖%.1f%%'
                         % (ov['common_support'][0], ov['common_support'][1],
                            ov['pct_treated_in_common_support'],
                            ov['pct_control_in_common_support'])])
    es = ADV.get('effective_sample_size', {})
    if es:
        s11_rows.append(['匹配后有效独立样本量', str(es['matched_pairs']),
                         'Kish有效对照=%.1f' % es['kish_effective_controls'],
                         '—',
                         '独立对照%d例；调和有效总量=%.1f；最大复用%d次'
                         % (es['independent_controls'],
                            es['harmonic_effective_total'], es['max_reuse'])])
    out.append((['分析', '例数/聚类数', '效应/统计量', 'P值', '备注'],
                s11_rows, 11, '进阶推断分析（GEE双聚类、亚组交互、稳健位置与失访校正）'))

    return out


# ============================================================
# 生成文档
# ============================================================
def build_document():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(2.54)
    sec.right_margin = Cm(2.54)

    # 题名
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run('补充材料')
    run.bold = True
    run.font.size = Pt(14)
    set_cn_font(run, '黑体', Pt(14))

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(10)
    run = p.add_run('腔镜甲状腺手术中甲状旁腺自体移植对术后甲状旁腺激素恢复轨迹的影响')
    run.font.size = Pt(10.5)
    set_cn_font(run, '黑体', Pt(10.5))

    add_body(doc, '本补充材料仅包含补充表与补充图，不含注释（note）。'
                  '所有数值的统计口径与正文一致，'
                  '来源为统一匹配队列（472对），配对比较均按匹配对标识符严格对齐。')

    # 补充表
    add_heading_cn(doc, '补充表', 1)
    for headers, rows, num, title in build_tables():
        add_table(doc, headers, rows, num, title)

    # 补充图
    doc.add_page_break()
    add_heading_cn(doc, '补充图', 1)
    png, pdf = make_flowchart()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run()
    r.add_picture(png, width=Cm(11.5))

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run('补充图 S1  患者筛选流程图')
    r.bold = True
    r.font.size = Pt(9)
    set_cn_font(r, '黑体', Pt(9))
    r = p.add_run('从原始病历记录到统一匹配队列的筛选流程，'
                  '各时间点可评价配对数与失访情况一并标注。')
    r.font.size = Pt(9)
    set_cn_font(r, '宋体', Pt(9))

    doc.save(OUTPUT)
    print('补充材料已保存至: %s' % OUTPUT)
    return OUTPUT


if __name__ == '__main__':
    print('=== 补充材料生成 ===')
    build_document()
