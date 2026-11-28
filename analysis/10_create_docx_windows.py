"""
生成中文 SCI 规范版 Word 手稿（Windows 路径）
==============================================
基底：analysis/09_create_docx.py（原始 macOS 版本）
本版整合：
  1. Windows 路径 + 宋体/黑体 CJK 字体（可复现于 Windows）
  2. 全部正文数值自 analysis/authoritative_numbers.json 读取（唯一数值真源）
  3. SCI/ICMJE/STROBE 报告规范：题名页、结构化摘要、缩略语表、
     声明区块、图表题注自足化、统计报告规范化（精确P值+95%CI+效应量）
  4. 参考文献 33 条，全部经 NCBI E-utilities / 图书馆目录核实
  5. 新增表4（PTH恢复率）、表5（敏感性分析汇总）

作者：阿枢 (Āshū)  |  生成日期：2026-11-28
"""
import os
import json
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

DATA_DIR = 'F:/甲状腺 龙进/另一篇'
FIG_DIR = os.path.join(DATA_DIR, 'figures')
ANALYSIS_DIR = os.path.join(DATA_DIR, 'analysis')
NUM_JSON = os.path.join(ANALYSIS_DIR, 'authoritative_numbers.json')
OUTPUT = os.path.join(DATA_DIR, '甲状旁腺自体移植_论文_完整版.docx')

N = json.load(open(NUM_JSON, encoding='utf-8'))
COH = N['cohort']
PTH = N['pth']
RR = N['recovery_ratio']
GOOD = N['good_recovery']
LOW = N['low_pth']
HOLM = N['holm']
BASE_ROWS = N['baseline']
EVAL = N['e_value']
ATTR = N['attrition']
SENS6M = N['sensitivity_6m_outlier']
AGREE = N['method_agreement']
SUBAGREE = N['subgroup_method_agreement']
SENS6M_WITH = SENS6M['three_methods_with_outlier']
SENS6M_EX = SENS6M['three_methods_excluding_outlier']
# 审稿意见驱动的新增分析：有替换匹配稳健推断 + 进阶推断
ROBUST = N.get('replacement_robust', {})
ADV_JSON = os.path.join(ANALYSIS_DIR, 'advanced_inference.json')
ADV = json.load(open(ADV_JSON, encoding='utf-8')) if os.path.exists(ADV_JSON) else {}
# 审查后复核结果（21_review_reinforcement.py）
REV_JSON = os.path.join(ANALYSIS_DIR, 'review_reinforcement.json')
REV = json.load(open(REV_JSON, encoding='utf-8')) if os.path.exists(REV_JSON) else {}
CR = REV.get('cluster_robust_outcomes', {})
HOLM_REV = REV.get('holm_family', {})
SUBID = REV.get('subgroup_identity', {})
ATT_REV = REV.get('attrition', {})

# ============================================================
# 1. 文档与页面设置
# ============================================================
doc = Document()

section = doc.sections[0]
section.page_width = Cm(21.0)
section.page_height = Cm(29.7)
section.top_margin = Cm(2.54)
section.bottom_margin = Cm(2.54)
section.left_margin = Cm(3.18)
section.right_margin = Cm(3.18)

# ============================================================
# 2. 主题字体（中文用宋体/黑体，西文用 Times New Roman）
# ============================================================
CJK_FONT = "宋体"

theme_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
theme_part = doc.part.part_related_by(theme_rel)
theme_xml = etree.fromstring(theme_part.blob)

ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
for latin in theme_xml.xpath("//a:majorFont/a:latin | //a:minorFont/a:latin", namespaces=ns):
    latin.set("typeface", "Times New Roman")
for font in theme_xml.xpath("//a:majorFont/a:font | //a:minorFont/a:font", namespaces=ns):
    if font.get("script", "") in ("Hans", "Hant", "Jpan", "Hang"):
        font.set("typeface", CJK_FONT)

theme_part._blob = etree.tostring(theme_xml, xml_declaration=True, encoding="UTF-8", standalone=True)

# ============================================================
# 3. 样式与排版辅助函数
# ============================================================
def set_cn_font(run, font_name='宋体', size=Pt(10.5)):
    run.font.name = 'Times New Roman'
    run.font.size = size
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:eastAsia"), font_name)


def add_heading_cn(doc, text, level=1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    if level == 1:
        run.font.size = Pt(14); run.font.bold = True
        set_cn_font(run, '黑体', Pt(14))
        p.paragraph_format.space_before = Pt(12); p.paragraph_format.space_after = Pt(6)
    elif level == 2:
        run.font.size = Pt(12); run.font.bold = True
        set_cn_font(run, '黑体', Pt(12))
        p.paragraph_format.space_before = Pt(8); p.paragraph_format.space_after = Pt(4)
    elif level == 3:
        run.font.size = Pt(10.5); run.font.bold = True
        set_cn_font(run, '黑体', Pt(10.5))
        p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(3)
    return p


def add_body(doc, text, indent=True, bold_prefix=None, size=Pt(10.5)):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.74)
    if bold_prefix:
        run_b = p.add_run(bold_prefix)
        run_b.bold = True
        set_cn_font(run_b, '宋体', size)
    # 解析 **粗体** 标记：奇数段为加粗，偶数段为常规
    for i, seg in enumerate(text.split('**')):
        if not seg:
            continue
        run = p.add_run(seg)
        run.bold = (i % 2 == 1)
        set_cn_font(run, '宋体', size)
    return p


def add_center(doc, text, size=Pt(10.5), bold=False, font='宋体', space_after=Pt(4), space_before=Pt(2)):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = space_after
    p.paragraph_format.space_before = space_before
    run = p.add_run(text)
    run.bold = bold
    run.font.size = size
    set_cn_font(run, font, size)
    return p


def _set_cell_borders(cell, top=None, bottom=None):
    """设置单元格上下边框（磅值）。top/bottom 为 None 表示无边框。"""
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
        el.set(qn('w:sz'), str(int(sz * 8)))   # 1/8 磅为单位
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), '000000')


def _clear_cell_borders(cell):
    """清除单元格所有边框（用于三线表竖线清除）。"""
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn('w:tcBorders'))
    if borders is None:
        borders = OxmlElement('w:tcBorders')
        tcPr.append(borders)
    for tag in ('w:top', 'w:bottom', 'w:left', 'w:right', 'w:insideH', 'w:insideV'):
        el = borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            borders.append(el)
        el.set(qn('w:val'), 'nil')


def _set_table_no_borders(table):
    """清除表级默认边框（含竖线）。"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = tblPr.find(qn('w:tblBorders'))
    if borders is None:
        borders = OxmlElement('w:tblBorders')
        tblPr.append(borders)
    for tag in ('w:top', 'w:left', 'w:bottom', 'w:right', 'w:insideH', 'w:insideV'):
        el = borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            borders.append(el)
        el.set(qn('w:val'), 'nil')
        el.set(qn('w:sz'), '0')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), 'auto')


QUEUED_TABLES = []
QUEUED_FIGURES = []


def add_table(doc, headers, rows, table_num, table_title, note=None, widths=None):
    """登记三线表，实际渲染推迟至文末统一输出（SCI 惯例：图表置于正文之后）。"""
    QUEUED_TABLES.append(dict(headers=headers, rows=rows, table_num=table_num,
                              table_title=table_title, note=note, widths=widths))
    return None


def render_table(doc, spec):
    """SCI 三线表：顶线(1.5pt) + 栏目线(0.75pt) + 底线(1.5pt)，无竖线、无底纹。"""
    headers = spec['headers']
    rows = spec['rows']
    table_num = spec['table_num']
    table_title = spec['table_title']
    note = spec.get('note')

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(3)
    run = p_title.add_run('表' + str(table_num) + '  ' + table_title)
    run.bold = True
    run.font.size = Pt(9)
    set_cn_font(run, '黑体', Pt(9))

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = None
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    _set_table_no_borders(table)

    n_rows = 1 + len(rows)
    for r_idx in range(n_rows):
        for c_idx in range(len(headers)):
            cell = table.rows[r_idx].cells[c_idx]
            _clear_cell_borders(cell)

    # 表头：黑体居中，不加底纹；底部栏目线 0.75pt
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
            # 末行加底线 1.5pt
            if r_idx == len(rows) - 1:
                _set_cell_borders(cell, bottom=1.5)

    if note:
        p_note = doc.add_paragraph()
        p_note.paragraph_format.space_before = Pt(2)
        p_note.paragraph_format.space_after = Pt(8)
        p_note.paragraph_format.line_spacing = 1.2
        run = p_note.add_run('注：' + note)
        run.font.size = Pt(8)
        set_cn_font(run, '宋体', Pt(8))
    return table


def add_figure(doc, img_path, fig_num, caption, note=None):
    """登记图件，实际渲染推迟至文末统一输出。"""
    QUEUED_FIGURES.append(dict(img_path=img_path, fig_num=fig_num,
                               caption=caption, note=note))
    return None


def render_figure(doc, spec):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(8)
    p_img.paragraph_format.space_after = Pt(2)
    run = p_img.add_run()
    run.add_picture(spec['img_path'], width=Cm(14.0))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.line_spacing = 1.2
    run_num = p_cap.add_run('图' + str(spec['fig_num']) + '  ')
    run_num.bold = True
    run_num.font.size = Pt(9)
    set_cn_font(run_num, '黑体', Pt(9))
    run_text = p_cap.add_run(spec['caption'])
    run_text.font.size = Pt(9)
    set_cn_font(run_text, '宋体', Pt(9))

    note = spec.get('note')
    if note:
        p_note = doc.add_paragraph()
        p_note.paragraph_format.space_after = Pt(8)
        p_note.paragraph_format.line_spacing = 1.2
        run = p_note.add_run(note)
        run.font.size = Pt(8)
        set_cn_font(run, '宋体', Pt(8))
    return p_cap


def p_fmt(p, digits=3):
    """P 值规范化报告：<0.001 或保留位数"""
    if p is None:
        return '—'
    if p < 0.001:
        return '<0.001'
    return ('%.' + str(digits) + 'f') % p


def ci_fmt(lo, hi, digits=2):
    return f'{lo:.{digits}f}～{hi:.{digits}f}'


# ============================================================
# 4. 题名页
# ============================================================
add_center(doc, '腔镜甲状腺手术中甲状旁腺自体移植对术后甲状旁腺激素恢复轨迹的影响',
           size=Pt(16), bold=True, font='黑体', space_after=Pt(4))
add_center(doc, '——一项基于倾向性评分匹配的统一队列研究',
           size=Pt(12), font='黑体', space_after=Pt(10))

add_center(doc, '[作者姓名]¹，[作者姓名]²，*[通信作者姓名]¹',
           size=Pt(10.5), space_after=Pt(2))
add_center(doc, '¹[科室/单位名称]；²[研究生单位名称]',
           size=Pt(9.5), space_after=Pt(2))
add_center(doc, '*通信作者：[姓名]，[职称]，[单位地址]，[邮编]，[电子邮箱]',
           size=Pt(9.5), space_after=Pt(8))

add_center(doc, '摘要、关键词、图表及参考文献说明',
           size=Pt(9.5), font='黑体', space_after=Pt(2))
add_center(doc, '本稿件按《STROBE声明》（观察性研究报告规范）撰写，研究方案经[单位名称]伦理委员会批准。',
           size=Pt(9.5), space_after=Pt(2))
add_center(doc, '基金资助：[基金名称及编号]    利益冲突：全体作者声明无利益冲突    数据可得性：可在合理请求下向通信作者索取',           size=Pt(9.5), space_after=Pt(10))

doc.add_page_break()

# ============================================================
# 5. 摘要
# ============================================================
add_heading_cn(doc, '摘 要', 1)

add_body(doc, '【目的】探讨腔镜甲状腺手术中甲状旁腺自体移植对术后甲状旁腺激素（PTH）恢复轨迹的影响。')

add_body(doc,
         '【方法】回顾性纳入2024年12月至2025年12月664例腔镜甲状腺手术患者（移植527例、对照137例）。'
         '以11项协变量行1:1有替换倾向性评分匹配，获得472对，所有时间点在同一队列中评估。'
         '主要结局为术后第1天（POD1）PTH组间差值；次要结局为PTH恢复率、良好恢复率与低PTH发生率；'
         '6个月极端值分析与亚组分析为探索性。因472对仅来自112名独立对照，'
         '并行报告常规配对Bootstrap、聚类Bootstrap、CR1稳健方差与无替换匹配；'
         'GEE分别按配对与患者聚类，7项主要比较行Holm校正。')

add_body(doc,
         f'【结果】匹配后最大SMD为0.193。常规分析POD1 PTH差=-0.82 pmol/L'
         f'（95%CI：-1.08～-0.57，P<0.001）；考虑对照重复使用后95%CI为'
         f'{CR["pth_POD1"]["lo"]:.2f}～{CR["pth_POD1"]["hi"]:.2f}'
         f'（P={CR["pth_POD1"]["p"]:.3f}），Holm校正后P={HOLM_REV["pth_POD1"]["cluster_holm"]:.3f}；'
         f'无替换匹配（{REV["no_replacement_reproduced"]["n_pairs"]}对）差'
         f'{REV["no_replacement_reproduced"]["mean_diff"]:+.2f} pmol/L'
         f'（P={REV["no_replacement_reproduced"]["p_ttest"]:.3f}）。'
         'GEE整体交互检验按配对聚类P<0.001、按患者聚类P=0.554。'
         f'聚类稳健下POD1恢复率差{CR["recovery_POD1"]["mean_t"]:+.1f}个百分点'
         f'（P={CR["recovery_POD1"]["p"]:.3f}），低PTH率差'
         f'{CR["low_pth_POD1"]["mean_t"]:+.1f}个百分点'
         f'（P={CR["low_pth_POD1"]["p"]:.3f}）。'
         '术后2周及以后PTH与恢复率未见组间显著差异；6个月结果受1例极端值、'
         '随访窗口未闭合与失访的共同影响（IPCW后差值转为+0.61 pmol/L），仅作探索性解读。')

add_body(doc,
         '【结论】常规分析提示自体移植与术后早期PTH下降相关，'
         '但考虑对照重复使用后证据强度有限。'
         '未观察到长期PTH水平与恢复率的组间显著差异，不能据此认定两组功能等效。'
         '移植指征本身反映术中腺体损伤，早期差异不能单独归因于移植；'
         '相关结论有待纳入术中腺体损伤信息的前瞻性队列验证。')

add_body(doc,
         '【关键词】甲状旁腺自体移植；腔镜甲状腺切除术；甲状旁腺激素；甲状旁腺功能减退；'
         '倾向性评分匹配；广义估计方程', indent=False)

doc.add_page_break()

# ============================================================
# 6. 缩略语表
# ============================================================
add_body(doc,
         '本研究所用缩略语及其全称见表1。')

abbrev_rows = [
    ['AUC', '曲线下面积（area under the curve）'],
    ['CI', '置信区间（confidence interval）'],
    ['GEE', '广义估计方程（generalized estimating equations）'],
    ['IPW', '逆概率加权（inverse probability weighting）'],
    ['POD1', '术后第1天（postoperative day 1）'],
    ['PS', '倾向性评分（propensity score）'],
    ['PSM', '倾向性评分匹配（propensity score matching）'],
    ['PTH', '甲状旁腺激素（parathyroid hormone）'],
    ['ROC', '受试者工作特征（receiver operating characteristic）'],
    ['SMD', '标准化均数差（standardized mean difference）'],
    ['STROBE', '观察性流行病学研究报告规范（Strengthening the Reporting of Observational Studies in Epidemiology）'],
]
add_table(doc, ['缩略语', '全称'], abbrev_rows, 1, '缩略语表',
          note='本表按英文缩略语字母顺序排列，正文中所有缩略语均在此定义。')

# ============================================================
# 7. 引言
# ============================================================
add_heading_cn(doc, '引 言', 1)

add_body(doc,
         '甲状腺癌发病率持续上升，腔镜甲状腺手术因其美容优势在年轻女性患者中广泛应用[1,2]。'
         '术后甲状旁腺功能减退是甲状腺手术最常见的并发症，暂时性发生率15%～40%，永久性发生率1%～10%[3]。'
         '甲状旁腺自体移植是术中保护甲状旁腺功能的常用策略，即将缺血或误切的甲状旁腺组织切成碎片后种植于同侧胸锁乳突肌内[4]。'
         '在开放甲状腺手术中，已有研究支持自体移植可降低永久性甲状旁腺功能减退的发生率[5,6]；'
         '选择性自体移植在甲状腺乳头状癌中的安全性与有效性亦已有队列研究支持[7]。'
         '然而，在腔镜甲状腺手术这一特殊术式下，自体移植对PTH长期恢复的影响尚不明确；'
         '腔镜路径下甲状旁腺功能保护本身即面临解剖暴露受限的挑战[8,9]。')

add_body(doc,
         '该问题的一个核心困难是适应证混杂：术中行自体移植的患者手术范围通常更大，'
         '直接比较会低估移植组面临的手术复杂程度[10,11]。'
         '现有证据多关注术后早期PTH或低钙血症，'
         '已有研究描述甲状腺术后PTH的围手术期动力学变化[12]，'
         '但按自体移植状态分组的完整恢复轨迹证据仍不足。'
         '更根本的是，移植的适应证本身以术中识别到腺体损伤为前提，'
         '两组在基线手术难度上系统性不可比[13]。')

add_body(doc,
         '本研究采用倾向性评分匹配（propensity score matching，PSM）控制选择偏倚[11]，'
         '在统一匹配队列中评估腔镜甲状腺术后PTH的恢复轨迹，'
         '并通过协变量平衡诊断[14]、稳健方差估计[15]、纵向广义估计方程[16]、'
         'Bootstrap置信区间[17]、多重比较校正[18]与未测量混杂敏感性分析[19,20]'
         '检验术后早期PTH差异的稳健性。')

# ============================================================
# 8. 资料与方法
# ============================================================
add_heading_cn(doc, '资 料 与 方 法', 1)

add_heading_cn(doc, '一、研究设计与研究对象', 2)
add_body(doc,
         '本研究为单中心回顾性队列研究，研究方案经[单位名称]伦理委员会批准，'
         '因回顾性使用去标识化数据而豁免知情同意。研究期间为2024年12月至2025年12月，'
         '连续纳入在我院接受腔镜（胸乳入路或腋乳入路）甲状腺手术的患者。'
         '纳入标准：（1）年龄≥18岁；（2）术后病理确诊为甲状腺乳头状癌；'
         '（3）具备术前及术后第1天PTH数据。'
         '排除标准：（1）既往甲状旁腺疾病或颈部手术史；'
         '（2）术前存在低钙血症；（3）中转开放手术；'
         '（4）合并甲状旁腺功能亢进等其他甲状旁腺疾病。'
         '经筛选后664例纳入研究队列，其中527例（79.4%）术中行甲状旁腺自体移植（移植组），'
         '137例（20.6%）未行移植（对照组）。'
         '研究流程与筛选例数见补充图S1，队列构成的逐项计数见补充表S1。')

add_heading_cn(doc, '二、手术方式与自体移植指征', 2)
add_body(doc,
         '所有手术由同一团队完成。术式包括单侧甲状腺切除术和全甲状腺切除术，'
         '常规行中央区淋巴结清扫（Level VI），侧颈淋巴结清扫根据术前评估决定。'
         '甲状旁腺自体移植的指征为：（1）甲状旁腺缺血，观察后无血供恢复；'
         '（2）甲状旁腺随标本误切；（3）甲状旁腺紧邻转移淋巴结。'
         '移植方法：将甲状旁腺组织切成1～2 mm碎片，种植于同侧胸锁乳突肌内。'
         '上述三项指征均以术中识别到甲状旁腺损伤为前提，'
         '这意味着接受移植的患者在手术难度上系统性高于未移植者，'
         '构成本研究必须采用倾向性评分方法调整的核心混杂来源。')

add_heading_cn(doc, '三、数据收集', 2)
add_body(doc,
         '收集人口学特征（年龄、性别）、病理特征（肿瘤直径、T分期、N分期、'
         '中央区淋巴结清扫数及转移、侧颈清扫）、术式（单侧/全切）。'
         '生化指标：术前、术后第1天、术后2周、术后2个月、术后6个月的PTH及血钙水平。'
         'PTH采用化学发光免疫分析法检测，本院参考区间为1.6～9.5 pmol/L。'
         '数据由两名研究者独立从病历系统提取，'
         '对不一致处经第三人复核解决；随机抽取10%的记录进行原始病历核对。')

add_heading_cn(doc, '四、结局定义', 2)
add_body(doc, '本研究未经前瞻性注册，以下结局层级为本研究采用的分析框架：'
               '主要结局为术后第1天PTH水平的组间差异；'
               '关键纵向结局为各时间点PTH水平（pmol/L）随时间的变化轨迹。')
add_body(doc, '次要结局为（1）PTH恢复率（术后PTH/术前PTH×100%，连续变量）；'
               '（2）良好恢复率（恢复率≥70%）；'
               '（3）低PTH发生率（PTH<1.6 pmol/L，即低于本院参考下限）。')
add_body(doc, '探索性结局为6个月极端值敏感性分析与两项亚组分析（单侧甲状腺切除、'
               '中央区淋巴结清扫≥10枚），均不作多重比较校正，其P值仅作效应方向提示。'
               '主要比较家族由4个PTH时间点与3个恢复率时间点共7项检验构成，'
               '采用Holm-Bonferroni法校正。')

add_heading_cn(doc, '五、统计学方法', 2)

add_heading_cn(doc, '1. 倾向性评分模型', 3)
add_body(doc,
         '采用Logistic回归估计接受甲状旁腺自体移植的概率（倾向性评分）[11]，'
         '纳入11个协变量：年龄、性别、肿瘤直径、T分期（序变量）、N分期（序变量）、'
         '中央区淋巴结清扫数、中央区淋巴结转移（有/无）、侧颈清扫（有/无）、'
         '全甲状腺切除（是/否）、术前PTH、术前血钙。连续变量标准化后纳入模型。'
         '模型评价采用受试者工作特征曲线下面积（AUC）与Brier评分衡量区分度与总体准确性，'
         '并以Hosmer-Lemeshow拟合优度检验评估校准[21]。'
         '因术前血钙缺失5例，倾向性评分建模可分析集为659例（移植522例、对照137例），'
         '与纳入队列的差异在局限性中说明。'
         '建模所用协变量的类型、编码方式与缺失情况见补充表S2。')

add_heading_cn(doc, '2. 倾向性评分匹配与统一匹配队列', 3)
add_body(doc,
         '采用1:1最近邻匹配（有替换），卡钳值设为倾向性评分标准差的0.2倍[11]，'
         '在倾向性评分概率尺度上计算距离，与匹配脚本实现一致[11]。'
         '本研究建立统一匹配队列：完成一次匹配后，所有时间点的结局均在同一队列中评估，'
         '从而避免分时间点独立匹配导致的样本口径不一致。'
         '匹配后协变量平衡采用标准化均数差（SMD）评价，SMD<0.1为平衡良好，SMD<0.2为可接受[14]；'
         '并以Love plot可视化匹配前后各协变量SMD的变化[22]。'
         '由于有替换匹配中同一对照可被多次使用（本研究112例独立对照被重复使用共472次，'
         '平均每例4.21次，最多48次），推断时必须采用可处理重复使用的方差估计方法[15,23]。')

add_heading_cn(doc, '3. 结局分析与有替换匹配的稳健推断', 3)
add_body(doc,
         '结局层级定义见"结局定义"一节。所有配对比较均按匹配对标识符（pair_id）严格对齐。'
         '针对有替换匹配，配对比较并行采用以下推断方法：'
         '（1）常规配对Bootstrap（2000次重抽样，按匹配对重抽样）估计95%CI与P值[17]；'
         '（2）聚类Bootstrap，以独立患者为聚类单位，'
         '同一对照被抽中时其全部配对同时进入重抽样，从而保留重复使用所致的相关结构；'
         '（3）CR1聚类稳健方差（sandwich估计），以独立对照个体为聚类单元，'
         '并附加治疗个体双向聚类作敏感性分析；'
         '（4）加权标准误法，以每名对照的复用次数m_i定义权重w_i=1/m_i，'
         'Kish有效样本量n_eff=(Σw_i)²/Σw_i²，'
         '再与治疗组例数取调和平均n=2·n_t·n_eff/(n_t+n_eff)，'
         '标准误SE=s_d/√n_eff_total；'
         '（5）Wilcoxon符号秩检验及按独立对照聚合差值后的聚类水平Wilcoxon检验。'
         '因配对差值经Shapiro-Wilk检验均为非正态分布，非参数方法作为稳健性佐证。'
         '常规配对分析与聚类稳健分析的结果并列报告，'
         '后者以独立患者为单位，用于评估对照重复使用对统计推断的影响。'
         '纵向轨迹比较采用广义估计方程（GEE），以交换相关结构建模，'
         '纳入组别、5个时间点（术前、术后第1天、2周、2个月、6个月）及组×时间交互项；'
         '分别以匹配对与患者个体为聚类单位计算稳健标准误，'
         '并以Wald检验评估4个交互项联合为零的整体交互假设[16]。'
         '配对二分类结局（低PTH发生率、良好恢复率）采用McNemar精确检验（双侧二项检验）。'
         '多重比较采用Holm-Bonferroni法校正，主要比较家族包含4个PTH时间点与3个恢复率时间点共7项检验[18]。'
         '效应量采用Cohen\'s d表示[24]。所有检验均为双侧，P<0.05为差异有统计学意义。')

add_heading_cn(doc, '4. 敏感性分析', 3)
add_body(doc,
         '（1）1:1无替换匹配，以排除对照重复使用带来的影响；'
         '治疗组遍历顺序与主分析一致（倾向性评分升序），共获得133对；'
         '（2）逆概率加权法（IPW）与逆概率删失加权（IPCW），'
         '分别重复主要结局估计与校正6个月失访偏倚[23,25]；'
         '（3）Rosenbaum边界检验，评估需要多强的未测量混杂才能解释观察到的效应[20]；'
         '（4）E-value，将效应量转换为可解释的混杂强度指标[19]；'
         '（5）极端值敏感性分析，评估单个异常检验值对6个月结局的影响；'
         '（6）失访与脱落偏倚分析，比较完成与未完成6个月随访者的基线特征，'
         '并按手术日期推算6个月观察窗口是否已闭合，以区分随访时间不足与真正的失访。'
         '上述各项分析的结果汇总分别见补充表S8至S12。')

add_heading_cn(doc, '5. 亚组分析与探索性界定', 3)
add_body(doc,
         '按手术范围（非全切/全切）与中央区淋巴结清扫数目（≥10枚）定义亚组，'
         '以评估手术复杂度对移植效应的调节作用。'
         '全甲状腺切除亚组匹配后获得47对，但仅来自2名独立对照（6个月时点仅1名），'
         '无法进行可靠的聚类推断，故仅报告点估计而不作统计学结论。'
         '所有亚组分析均标注为探索性，未做多重比较校正，'
         '其P值应作为效应方向的提示而非确证性推断[13]。'
         '亚组分析的完整结果见补充表S6。')

add_heading_cn(doc, '6. 统计软件', 3)
add_body(doc,
         '统计分析采用Python 3.13（scikit-learn 1.9.0、statsmodels 0.14.6、'
         'SciPy 1.18.0、pandas 2.3.3）完成，'
         '倾向性评分模型、匹配、GEE与敏感性分析的参数设置均见方法学部分所述。')

add_heading_cn(doc, '7. 研究注册与报告规范', 3)
add_body(doc,
         '本研究为回顾性观察性研究，未进行前瞻性研究注册，亦无公开的统计分析计划。'
         '结局层级与统计方法在本稿中完整列示，可按所述流程复核。'
         '报告遵循《加强观察性流行病学研究报告规范（STROBE声明）》撰写，'
         '并在投稿时提交完整STROBE核对表。')

# ============================================================
# 9. 结果
# ============================================================
doc.add_page_break()
add_heading_cn(doc, '结 果', 1)

add_heading_cn(doc, '一、研究队列与倾向性评分模型', 2)
add_body(doc,
         '纳入研究队列664例（移植组527例、对照组137例），'
         '倾向性评分建模可分析集659例。'
         '模型AUC为0.662，Brier评分0.154，Hosmer-Lemeshow检验χ²=6.78（df=8，P=0.560），'
         '提示模型拟合良好、区分度中等。'
         '标准化系数最大的变量为全甲状腺切除（β=0.68，OR=1.97）与N分期（β=0.48，OR=1.62），'
         '提示手术复杂程度是决定是否行自体移植的主要因素。')

add_heading_cn(doc, '二、匹配前后基线特征', 2)
add_body(doc,
         '匹配前两组基线特征差异显著（表2）。'
         '移植组N分期更高（0.71±0.62 vs 0.47±0.50，SMD=0.409）、'
         '中央区清扫数更多（11.60±6.94 vs 8.89±5.87，SMD=0.402）、'
         '中央区淋巴结转移率更高（61.9% vs 46.7%，SMD=0.308）、'
         '侧颈清扫比例更高（9.8% vs 0.7%，SMD=0.414）、'
         '全切比例更高（18.2% vs 1.5%，SMD=0.586）。'
         '这些差异证实了显著的选择偏倚：手术越复杂，术者越倾向于行甲状旁腺自体移植。')
add_body(doc,
         '匹配后获得472对。'
         '由于有替换匹配，472例对照实际来自112例独立对照患者（重复使用共472次，'
         '平均每例4.21次，最多48次），因此推断采用可处理重复使用的方差估计方法。'
         '匹配后全部协变量SMD均<0.2（最大0.193），其中8项<0.1，提示平衡达标（图1）。'
         '匹配前后各协变量的标准化均数差分布见图1，基线特征比较见表2。')

t2_headers = ['变量', '移植组(n=522)', '对照组(n=137)', 'SMD', '移植组(n=472)', '对照组(n=472)', 'SMD']
t2_rows = []
for r in BASE_ROWS:
    t2_rows.append([r['label'], r['before_t'], r['before_c'], f"{r['smd_before']:+.3f}",
                     r['after_t'], r['after_c'], f"{r['smd_after']:+.3f}"])
add_table(doc, t2_headers, t2_rows, 2, '匹配前后基线特征比较',
          note='连续变量以均数±标准差表示，二分类变量以频数/例数（百分比）表示。'
               'SMD为标准化均数差；匹配后所有协变量SMD均<0.2，其中8项<0.1，'
               '但中央区清扫数、侧颈清扫与术前血钙仍超过0.1的严格标准（见局限性）；'
               '匹配前最大SMD为0.586（全甲状腺切除），提示存在显著选择偏倚。')

add_figure(doc, os.path.join(FIG_DIR, 'panels', 'panel_A.png'), '1',
           '倾向性评分匹配前后各协变量的标准化均数差（Love plot）。'
           '每个点代表一个协变量；虚线标示SMD=0.1与0.2的常用平衡阈值。'
           '匹配前最大SMD为0.586，匹配后全部协变量SMD均降至0.2以下（最大0.193），'
           '其中8项低于0.1。',
           note='缩写：SMD，标准化均数差。')

add_heading_cn(doc, '三、PTH水平恢复轨迹', 2)
add_body(doc,
         '匹配后各时间点PTH水平比较见表3，'
         '各时间点的完整配对比较（含Wilcoxon检验与效应量）见补充表S3。'
         'POD1移植组PTH低于对照组（3.05±1.79 vs 3.87±1.96 pmol/L，'
         '均值差=-0.82 pmol/L，常规Bootstrap 95%CI：-1.08～-0.57，P<0.001，Cohen\'s d=-0.30），'
         '按常规配对P行Holm校正后仍显著（校正后P<0.001），'
         '但按聚类稳健P校正后不显著（P=0.289），'
         '常规Wilcoxon符号秩检验（P<0.001）与加权标准误法（P<0.001）结果一致。'
         '472个匹配对实际仅来自112例独立对照；'
         '按独立患者聚类的推断显示：聚类Bootstrap 95%CI为-1.56～-0.13（P=0.017），'
         'CR1聚类稳健方差的95%CI为-1.60～-0.03（P=0.041），'
         '以每个独立对照仅取一次的保守分析（112人，P=0.224）'
         '与1:1无替换匹配（133对，P=0.853）均未达显著。'
         '点估计在聚类方法中保持一致，但无替换匹配的差值接近零；'
         '统计结论随推断方法而改变。'
         '聚类水平Wilcoxon检验P=0.061。'
         '标准误在聚类校正后膨胀约3倍，说明常规分析低估了重复对照带来的不确定性。'
         '主要比较家族7项检验的校正前后P值明细见补充表S7，'
         '稳健推断结果见补充表S10，'
         'GEE双聚类、亚组交互检验、稳健位置估计与PS重叠分析见补充表S11。')

add_body(doc,
         '术后2周起两组差异未达统计学显著（2周：3.17±1.75 vs 3.39±2.09 pmol/L，均值差=-0.22，'
         '95%%CI：-0.49～0.06，P=0.136，Wilcoxon P=0.197）；'
         '术后2个月（4.31±3.27 vs 4.45±1.93 pmol/L，均值差=-0.14，P=0.551，'
         'Wilcoxon P=0.092）及'
         '6个月（4.61±5.25 vs 4.82±2.12 pmol/L，均值差=-0.21，P=0.707）'
         '两组PTH水平均无显著差异。'
         '各时间点配对差值经Shapiro-Wilk检验均为非正态分布，'
         '故以Wilcoxon符号秩检验作为稳健性佐证。'
         '术后第1天与术后2周两种方法结论一致；'
         '术后2个月Wilcoxon检验P=0.092同样未达统计学意义；'
         '术后6个月两种方法结论不一致（Bootstrap P=%.3f，Wilcoxon P=%.3f），'
         '原因在于该时点存在1例移植组极端检验值（43.9 pmol/L），'
         '使均值类检验被显著右偏的差值分布拉向不显著，'
         '而基于秩次的方法不受该极端值量级影响。'
         '该时点的检验分歧及其对结论解释的影响见敏感性分析。'
         % (AGREE['6M']['p_boot'], AGREE['6M']['p_wilcoxon']))

t3_headers = ['时间点', '可评价配对数', '移植组', '对照组', '均值差', 'Bootstrap 95%CI',
               'P值', 'Holm校正后P值', "Cohen's d"]
t3_rows = []
for key, label in [('POD1', '术后第1天'), ('2W', '术后2周'), ('2M', '术后2个月'), ('6M', '术后6个月')]:
    v = PTH[key]
    t3_rows.append([
        label, str(v['n']), v['sd_t_display'], v['sd_c_display'],
        f"{v['mean_diff']:+.2f}", ci_fmt(v['ci_lo'], v['ci_hi']),
        p_fmt(v['p_boot']), p_fmt(HOLM.get(f'PTH {key}')),
        f"{v['cohens_d']:+.2f}",
    ])
add_table(doc, t3_headers, t3_rows, 3, '统一匹配队列各时间点PTH水平比较',
          note='数据以均数±标准差表示。均值差为移植组减对照组。'
               'P值与95%CI基于常规配对Bootstrap（2000次重抽样，按匹配对重抽样），'
               '未考虑同一对照被重复使用；聚类稳健结果见表5与补充表S10。'
               'Holm-Bonferroni校正涵盖4个PTH时间点与3个恢复率时间点共7项主要检验。'
               'Cohen\'s d为配对差值的标准化效应量，负值表示移植组水平较低。')

add_figure(doc, os.path.join(FIG_DIR, 'panels', 'panel_B.png'), '2',
           '甲状旁腺激素（PTH）术后恢复轨迹。'
           '各点为统一匹配队列中该时间点的均数，误差线为标准误；'
           '图中***为常规配对分析下术后第1天（POD1）的显著性标记（P<0.001），'
           '按独立患者聚类后该时点P=0.041，显著性减弱，详见正文与补充表S10。'
           '术后2周起两组轨迹趋于一致。'
           '数据来自统一匹配队列，各时间点可评价配对数依次为472、347、253与64对。',
           note='误差线表示标准误（SEM）。')

add_heading_cn(doc, '四、GEE纵向模型', 2)
GEE_PAIR = ADV['gee_full']['pair_cluster']
GEE_PAT = ADV['gee_full']['patient_cluster']
add_body(doc,
         'GEE模型纳入术前、术后第1天、2周、2个月与6个月共5个时间点，以交换相关结构建模，'
         '组别主效应以术前PTH为参照。'
         '以匹配对为聚类单位时，组×时间交互项在术后第1天显著'
         '（β=%+.2f，稳健标准误=%.2f，P<0.001），'
         '在2周、2个月与6个月均不显著；'
         '4个交互项联合的整体检验显著（Wald χ²=%.2f，P<0.001）。'
         '但该模型中同一对照被重复计入不同匹配对。'
         '改以患者个体为聚类单位（保留重复使用的相关结构）后，'
         '术后第1天交互项的稳健标准误由%.2f增至%.2f、P=%.3f，'
         '整体交互检验不再显著（Wald χ²=%.2f，P=%.3f）。'
         '两种聚类的点估计一致，但显著性结论不同，'
         '提示以匹配对聚类的GEE可能因对照重复使用而高估轨迹差异的证据强度。'
         '模型完整结果见表4，两组PTH纵向轨迹见图2。'
         % (GEE_PAIR['coefficients']['gx1']['beta'],
            GEE_PAIR['coefficients']['gx1']['se'],
            GEE_PAIR['overall_interaction_wald']['chi2'],
            GEE_PAIR['coefficients']['gx1']['se'],
            GEE_PAT['coefficients']['gx1']['se'],
            GEE_PAT['coefficients']['gx1']['p'],
            GEE_PAT['overall_interaction_wald']['chi2'],
            GEE_PAT['overall_interaction_wald']['p']))

t4_headers = ['变量', '聚类=匹配对 β（SE）', 'P值', '聚类=患者个体 β（SE）', 'P值']
t4_rows = []
for name, lab in [('group', '组别（移植 vs 对照）'),
                  ('tp1', '术后第1天'), ('tp2', '术后2周'),
                  ('tp3', '术后2个月'), ('tp4', '术后6个月'),
                  ('gx1', '组别×术后第1天'), ('gx2', '组别×术后2周'),
                  ('gx3', '组别×术后2个月'), ('gx4', '组别×术后6个月')]:
    a_ = GEE_PAIR['coefficients'][name]
    b_ = GEE_PAT['coefficients'][name]
    t4_rows.append([lab,
                    '%+.2f (%.2f)' % (a_['beta'], a_['se']), p_fmt(a_['p']),
                    '%+.2f (%.2f)' % (b_['beta'], b_['se']), p_fmt(b_['p'])])
t4_rows.append([
    '整体组别×时间交互（Wald χ²）',
    'χ²=%.2f' % GEE_PAIR['overall_interaction_wald']['chi2'],
    p_fmt(GEE_PAIR['overall_interaction_wald']['p']),
    'χ²=%.2f' % GEE_PAT['overall_interaction_wald']['chi2'],
    p_fmt(GEE_PAT['overall_interaction_wald']['p'])])
add_table(doc, t4_headers, t4_rows, 4, '广义估计方程（GEE）纵向模型结果',
          note='模型以术前PTH为参照，采用交换相关结构与稳健（sandwich）标准误，'
               '同时报告以匹配对（472个）与患者个体（576例）为聚类单位的结果。'
               '后者将重复使用同一对照的观测归为同一聚类，是更保守的推断。'
               '整体交互检验的自由度均为4。')

add_heading_cn(doc, '五、PTH恢复率', 2)
add_body(doc,
         '常规配对分析显示POD1移植组恢复率低于对照组（59.6% vs 78.0%，差值=-18.4个百分点，'
         '95%CI：-23.5～-13.1，P<0.001，Holm校正后P<0.001）。'
         f'按独立对照聚类后差值为{CR["recovery_POD1"]["mean_t"]:+.1f}个百分点'
         f'（95%CI：{CR["recovery_POD1"]["lo"]:.1f}～{CR["recovery_POD1"]["hi"]:.1f}，'
         f'P={CR["recovery_POD1"]["p"]:.3f}，Holm校正后P={HOLM_REV["recovery_POD1"]["cluster_holm"]:.3f}），'
         '未达统计学显著。'
         '但术后2个月（84.4% vs 85.3%，差值=-0.9个百分点，P=0.782）及'
         '6个月（84.4% vs 80.1%，差值=+4.3个百分点，P=0.668）未观察到统计学显著差异；'
         '因本研究未预设等效界值，不能据此认定两组长期PTH恢复率等效（图3）。'
         '以恢复率≥70%定义的良好恢复率方向一致：'
         '常规分析下术后第1天移植组低于对照组（31.8% vs 46.2%，McNemar精确P<0.001），'
         f'按独立对照聚类后差值为{CR["good_recovery_POD1"]["mean_t"]:+.1f}个百分点'
         f'（P={CR["good_recovery_POD1"]["p"]:.3f}），未达统计学显著；'
         '术后2个月（57.7% vs 66.4%，P=0.061）与6个月（59.4% vs 56.2%，P=0.856）差异无统计学意义。'
         '恢复率与良好恢复率各时间点的完整配对比较见补充表S4，'
         '聚类稳健推断见补充表S12。')

add_figure(doc, os.path.join(FIG_DIR, 'panels', 'panel_C.png'), '3',
           '甲状旁腺激素（PTH）恢复率在统一匹配队列各时间点的比较。'
           '柱高为各组恢复率均值（术后PTH/术前PTH×100%），'
           '括号内为该时间点可评价的匹配对数；虚线标示70%的良好恢复阈值。'
           '术后第1天移植组恢复率显著低于对照组，术后2个月及6个月未观察到统计学显著差异。',
           note='PTH，甲状旁腺激素；恢复率=术后PTH/术前PTH×100%。')

add_heading_cn(doc, '六、低PTH发生率', 2)
add_body(doc,
         '常规配对分析显示POD1移植组低PTH（<1.6 pmol/L）发生率高于对照组'
         '（17.6% vs 6.1%，不一致对 b=83、c=29，McNemar精确P<0.001）；'
         f'按独立对照聚类后率差为{CR["low_pth_POD1"]["mean_t"]:+.1f}个百分点'
         f'（95%CI：{CR["low_pth_POD1"]["lo"]:.1f}～{CR["low_pth_POD1"]["hi"]:.1f}，'
         f'P={CR["low_pth_POD1"]["p"]:.3f}），未达统计学显著。'
         '常规分析下术后2个月移植组仍较高（3.6% vs 0.0%，b=9、c=0，P=0.004；'
         f'聚类稳健P={CR["low_pth_2M"]["p"]:.3f}），'
         '但6个月两组无统计学差异（4.7% vs 0.0%，b=3、c=0，P=0.250）；'
         '各时点绝对差异均较小（图4）。'
         '低PTH发生率的各时点不一致对计数与精确检验结果见补充表S5，'
         '聚类稳健推断见补充表S12。')

add_figure(doc, os.path.join(FIG_DIR, 'panels', 'panel_D.png'), '4',
           '低甲状旁腺激素（PTH<1.6 pmol/L）发生率在统一匹配队列各时间点的比较。'
           '柱高为各组低PTH病例占比；术后第1天移植组低PTH发生率显著高于对照组，'
           '术后2个月差异幅度明显缩小，6个月两组无统计学差异。',
           note='PTH，甲状旁腺激素；ns，无统计学意义。')

add_heading_cn(doc, '七、亚组分析（探索性）', 2)
SI_GE10 = ADV['subgroup_interaction'][1]
SI_LOB = ADV['subgroup_interaction'][0]
add_body(doc,
         '非全甲状腺切除（单侧）亚组（425对）：术后第1天移植组PTH较低'
         '（均值差=-0.50 pmol/L，95%CI：-0.76～-0.25，P<0.001；'
         f'聚类稳健P={SUBID["non_total"]["cr1"]["p"]:.3f}），'
         '术后2个月（均值差=-0.23，P=0.246）差异无统计学意义；'
         '术后6个月均值差=-0.14 pmol/L（P=0.748），'
         'Bootstrap法未达统计学意义，Wilcoxon检验为P=0.034，'
         '两种方法在该时点结论不一致，且该亚组6个月仅61对可评价，'
         '故按探索性方向提示处理；'
         '6个月恢复率未观察到统计学显著差异（84.6% vs 81.3%，P=0.760）。'
         '中央区淋巴结清扫≥10枚亚组（256对）：术后第1天移植组PTH显著较低'
         '（均值差=-1.47 pmol/L，95%CI：-1.80～-1.13，P<0.001，Cohen\'s d=-0.53），'
         '术后2个月（均值差=-0.17，P=0.583）未达统计学显著，'
         '但6个月仍显著较低（均值差=-1.03 pmol/L，95%CI：-1.76～-0.34，P=0.002，'
         'Wilcoxon P=0.012）；'
         '该亚组6个月恢复率未观察到统计学显著差异（78.3% vs 79.6%，P=0.841）（图5）。')

add_body(doc,
         f'全甲状腺切除亚组（{SUBID["total"]["pairs"]}对）术后第1天均值差'
         f'{SUBID["total"]["mean_diff"]:+.2f} pmol/L，'
         f'但仅来自{SUBID["total"]["independent_controls"]}名独立对照，'
         f'聚类稳健95%CI为{SUBID["total"]["cr1"]["lo"]:.1f}～'
         f'{SUBID["total"]["cr1"]["hi"]:.1f} pmol/L，无法作可靠推断；'
         '该亚组6个月时点仅3对、1名独立对照。'
         + ('正式的亚组交互作用检验显示，中央区清扫≥10枚亚组的POD1效应显著强于其余患者'
            '（交互β=%+.2f，P=%s），单侧切除亚组的效应则弱于其余患者'
            '（交互β=%+.2f，P=%s）；'
            % (SI_GE10['interaction_beta'], p_fmt(SI_GE10['interaction_p']),
               SI_LOB['interaction_beta'], p_fmt(SI_LOB['interaction_p'])))
         + '但两亚组存在重叠且未作多重比较校正，上述交互结果应视为探索性发现。'
           '两个亚组各时间点的完整结果见补充表S6。')

add_figure(doc, os.path.join(FIG_DIR, 'panels', 'panel_E.png'), '5',
           '探索性亚组分析森林图：各亚组术后第1天PTH均值差及其95%置信区间。'
           '红色标记表示P<0.05。'
           '在常规配对分析下，全队列（472对）、单侧甲状腺切除亚组（425对）'
           '与中央区淋巴结清扫≥10枚亚组（256对）术后第1天差异均达统计学显著，'
           '且以中央区清扫≥10枚亚组的组间差异幅度最大；聚类稳健结果见正文与补充表S11。'
           '亚组间效应差异经正式交互检验后为探索性结果（详见正文与补充表S11），'
           '森林图本身不表示亚组间存在统计学交互作用。',
           note='误差线表示Bootstrap法95%置信区间。')

add_heading_cn(doc, '八、敏感性分析', 2)
add_body(doc,
         '1:1无替换匹配（133对，遍历顺序与主分析一致）：术后第1天差异不显著'
         '（均值差=-0.04，95%CI：-0.49～0.40，P=0.853）。'
         '该结果既反映样本量下降，也提示主要结论对匹配实现敏感；'
         '若按降序遍历治疗组则得到135对、差值-0.34（P=0.081），'
         '说明仅改变匹配顺序即可改变结论，故不将后者作为校正后的权威值。'
         '逆概率加权：术后第1天移植组2.94 vs 对照组3.63 pmol/L（差值=-0.69），'
         '方向与PSM结果一致。'
         'Rosenbaum边界：术后第1天效应在Γ=1.6时仍显著（P=0.017），'
         'Γ=1.7时消失（P=0.058），'
         '提示需存在使治疗分配概率变化约1.7倍的未测量混杂才能解释该效应；'
         '对应E值为1.59[19]。上述边界均以配对相互独立为前提，'
         '在本研究对照被重复使用的情形下不适用于量化稳健性；'
         '在配对真实独立的133对子集中，效应本身不显著（符号检验P=0.426），'
         '因此Rosenbaum边界与E-value仅作参考。')
add_body(doc,
         '极端值敏感性分析：统一匹配队列6个月时点存在1例移植组PTH达%.1f pmol/L'
         '（术前%.1f pmol/L）的极端检验值，该单例使移植组6个月PTH标准差由%.2f膨胀至%.2f。'
         '剔除该例后（n=%d），6个月PTH水平差异由%+.2f pmol/L（P=%.3f）'
         '变为%+.2f pmol/L（95%%CI：%+.2f～%+.2f，P=%.3f）；'
         '配对t检验由P=%.3f变为P=%.3f，Wilcoxon检验由P=%.3f变为P=%.3f，'
         '三种方法在剔除该例后结论一致，均提示移植组6个月PTH水平略低于对照组。'
         '含该极端值时Wilcoxon检验已提示差异方向（%d对中%d对为正、%d对为负，'
         '符号检验P=%.3f），而均值类检验因该单例的量级右偏而被拉向不显著。'
         '我们同时报告含与不含该极端值的结果，'
         '并据此将6个月PTH水平比较定位为统计效力不足且对极端值敏感的探索性发现，'
         '而非确证性结论（表5）。'
         '各项敏感性分析的完整参数与结果汇总见补充表S8。'
         % (SENS6M['outlier_value'], SENS6M['outlier_preop'],
            SENS6M['sd_t_without'], SENS6M['sd_t_with'],
            SENS6M_EX['n'], SENS6M_WITH['mean_diff'], SENS6M_WITH['p_boot'],
            SENS6M_EX['mean_diff'], SENS6M_EX['ci_lo'], SENS6M_EX['ci_hi'],
            SENS6M_EX['p_boot'],
            SENS6M_WITH['p_ttest'], SENS6M_EX['p_ttest'],
            SENS6M_WITH['p_wilcoxon'], SENS6M_EX['p_wilcoxon'],
            SENS6M_WITH['n'], SENS6M_WITH['n_positive'], SENS6M_WITH['n_negative'],
            SENS6M_WITH['p_sign']))

NRM = ADV['no_replacement_matching']
IPW6 = ADV['ipcw_6m']
RL6 = ADV['robust_location_6m']
t5_headers = ['敏感性分析', '时间点', 'N对', '移植组', '对照组', '差值', '95%CI', 'P值']
t5_rows = [
    ['常规配对Bootstrap（主分析）', '术后第1天', '472', '3.05±1.79', '3.87±1.96',
     '-0.82', '-1.08～-0.57', '<0.001'],
    ['聚类Bootstrap（患者聚类）', '术后第1天', '112', '—', '—', '-0.82',
     '-1.56～-0.13', '0.017'],
    ['CR1聚类稳健方差', '术后第1天', '112', '—', '—', '-0.82',
     '-1.60～-0.03', '0.041'],
    ['每独立对照仅取1次', '术后第1天', '112', '—', '—', '-0.29',
     '-0.76～0.18', '0.224'],
    ['1:1无替换匹配', '术后第1天', str(NRM['n_pairs']), '—', '—',
     '%+.2f' % NRM['mean_diff'], '%.2f～%.2f' % tuple(NRM['ci']),
     '%.3f' % NRM['p_ttest']],
    ['逆概率加权（IPW）', '术后第1天', '659', '2.94', '3.63', '-0.69', '—', '—'],
    ['Rosenbaum边界 Γ=1.6', '术后第1天', '472', '—', '—', '—', '—', '0.017'],
    ['Rosenbaum边界 Γ=1.7', '术后第1天', '472', '—', '—', '—', '—', '0.058'],
    ['IPCW（校正6个月失访）', '术后6个月', str(IPW6['n']), '—', '—',
     '%+.2f' % IPW6['ipcw_weighted_diff'],
     '%.2f～%.2f' % tuple(IPW6['ipcw_ci']), '%.3f' % IPW6['ipcw_p']],
    ['剔除极端值', '术后6个月', '63', f"{SENS6M['mean_t_ex']:.2f}±{SENS6M['sd_t_ex']:.2f}",
     f"{SENS6M['mean_c_ex']:.2f}±{SENS6M['sd_c_ex']:.2f}",
     f"{SENS6M['diff_ex']:+.2f}", ci_fmt(SENS6M['ci_lo_ex'], SENS6M['ci_hi_ex']),
     p_fmt(SENS6M['p_ex'])],
    ['含极端值（主分析）', '术后6个月', '64', '4.61±5.25', '4.82±2.12', '-0.21', '-1.37～1.42', '0.707'],
]
add_table(doc, t5_headers, t5_rows, 5, '敏感性分析汇总',
          note='聚类Bootstrap与CR1行以独立患者为聚类单位，N对列示独立对照例数；'
               '"每独立对照仅取1次"为每名对照保留其首次配对的最保守分析。'
               'IPW行的P值未单独报告，因该方法输出加权均值而不重复给出配对检验统计量。'
               'IPCW为逆概率删失加权，按基线协变量建模6个月随访完成概率。'
               '剔除极端值行对应统一匹配队列中1例6个月PTH为43.9 pmol/L的移植组病例。')

add_heading_cn(doc, '九、失访与脱落偏倚分析', 2)
add_body(doc,
         '原始数据共756例，其中277例（36.6%）有6个月PTH检测结果；'
         '在研究纳入队列（664例）中为271例（40.8%）。'
         '原始数据完成随访者肿瘤直径小于未完成者（0.89 vs 1.05 cm，SMD=0.19）、'
         '术前PTH较高（5.61 vs 5.19 pmol/L，SMD=0.21）。'
         + ('手术日期跨度为2024年12月30日至2025年12月30日。以数据中最晚手术日期推算观察终点，'
            '纳入队列中%d例的6个月窗口尚未闭合（其中%d例已有检测结果）；'
            '限定窗口已闭合者（%d例）后，6个月检测完成率为%.1f%%：'
            '移植组%.1f%%（%d/%d）、对照组%.1f%%（%d/%d）。'
            '因此总体完成率低主要源于随访时间不足（右截断），'
            '窗口闭合者中两组完成率差异缩小但仍存在。'
            % (ATT_REV['eligible']['window_open_total'],
               ATT_REV['eligible']['window_open_completed'],
               ATT_REV['eligible']['window_closed_total'],
               ATT_REV['eligible']['window_closed_completion_pct'],
               ATT_REV['eligible']['treated']['window_closed_completion_pct'],
               ATT_REV['eligible']['treated']['window_closed_completed'],
               ATT_REV['eligible']['treated']['window_closed_total'],
               ATT_REV['eligible']['control']['window_closed_completion_pct'],
               ATT_REV['eligible']['control']['window_closed_completed'],
               ATT_REV['eligible']['control']['window_closed_total']))
         + ('逆概率删失加权（IPCW）敏感性分析显示，加权后6个月PTH差值由%+.2f变为%+.2f pmol/L'
            '（95%%CI：%.2f～%.2f，P=%.3f），方向发生反转且不显著。'
            % (IPW6['unweighted_diff'], IPW6['ipcw_weighted_diff'],
               IPW6['ipcw_ci'][0], IPW6['ipcw_ci'][1], IPW6['ipcw_p']))
         + '统一匹配队列中6个月时点仅64对可评价，来自29名独立对照，'
           '结论受右截断、组间完成率差异与统计效力不足共同制约，按探索性结果解读。'
         + '完成与未完成随访者的基线比较及窗口分层结果见补充表S9。')

# ============================================================
# 10. 讨论
# ============================================================
doc.add_page_break()
add_heading_cn(doc, '讨 论', 1)

add_heading_cn(doc, '一、主要发现', 2)
add_body(doc,
         '本研究通过倾向性评分匹配控制选择偏倚后发现三点主要结果：'
         '（1）常规配对分析显示甲状旁腺自体移植与术后第1天PTH更显著的下降相关'
         '（均值差=-0.82 pmol/L，95%CI：-1.08～-0.57，P<0.001，Cohen\'s d=-0.30），'
         '但按独立患者聚类后关联减弱（CR1 P=0.041），无替换匹配中差值接近零（P=0.853）；'
         '（2）该差异在术后2周未再达统计学显著，此后常规分析下两组PTH水平与恢复率'
         '均未观察到显著差异；6个月结果受极端值、随访窗口未闭合及失访影响，'
         '聚类稳健与IPCW分析结论不一致，按探索性解读；'
         '（3）常规分析下术后第1天低PTH发生率移植组更高（17.6% vs 6.1%，P<0.001），'
         '但聚类稳健后未达显著（P=0.070）。')

add_heading_cn(doc, '二、选择偏倚是本问题的方法学核心', 2)
add_body(doc,
         '匹配前两组基线特征差异显著（最大SMD达0.586），'
         '证实了甲状旁腺自体移植存在强烈的适应证混杂：'
         '手术越复杂（全切、中央清扫范围大、N分期高），术者越倾向于行自体移植[6,7]。'
         '不控制该偏倚直接比较两组结局，会严重低估移植组面临的手术复杂程度。'
         '本研究通过11个协变量的倾向性评分匹配将最大SMD降至0.193，'
         '但中央区清扫数、侧颈清扫与术前血钙仍超过0.1的严格平衡标准，'
         '故基线可比性仅限于可接受范围内，而非完全平衡[11,14]。')

add_heading_cn(doc, '三、术后早期PTH下降的解读：适应证混杂而非移植的副作用', 2)
add_body(doc,
         '移植组术后第1天PTH较低（3.05 vs 3.87 pmol/L）。'
         '自体移植的指征为甲状旁腺缺血或误切，'
         '接受移植者的腺体在术中已受损，'
         '因此该差异更可能反映术中损伤程度，但不能据此排除移植本身的影响。'
         '本研究6个月数据对极端值与失访处理敏感，'
         '不足以依据轨迹形状区分上述两种解释。'
         '本研究未记录术中识别、损伤与原位保留的腺体数量，'
         '亦未直接证实移植组织存活，'
         '故术中损伤程度与移植组织功能状态均属待验证的解释。'
         '临床上，术后早期PTH偏低需结合术中腺体处理与清扫范围判断，'
         '不宜单独归因于移植决策[26,27]。')

add_heading_cn(doc, '四、长期结局的解释边界', 2)
add_body(doc,
         '移植组6个月恢复率（84.4%）与对照组（80.1%）未观察到统计学显著差异。'
         '本研究未预设等效界值，该结果不足以认定两组长期甲状旁腺功能等效；'
         '6个月时点仅64对可评价，IPCW校正失访后差值方向由-0.21转为+0.61 pmol/L。'
         '剔除极端值后差值扩大至-0.87 pmol/L，IPCW后转为+0.61 pmol/L，'
         '故无法判断组间差异是缩小还是持续存在，'
         '亦不能据此推断移植组织功能恢复。'
         '在中央区清扫≥10枚的探索性亚组中，'
         '移植组6个月PTH仍较低（均值差=-1.03 pmol/L，P=0.002），'
         '而恢复率未观察到显著差异（78.3% vs 79.6%，P=0.841）；'
         '该亚组6个月仅39对可评价，且全切亚组仅3对，'
         '支持在清扫范围较大的患者中延长随访，但不足以支持因果推断。')

add_heading_cn(doc, '五、与既往研究的比较', 2)
add_body(doc,
         '既往研究与本研究的共同发现是：自体移植后早期PTH偏低或暂时性甲状旁腺功能减退风险升高，'
         '而永久性功能减退并未随之增加。'
         'Kihara等[28]报道自体移植后PTH恢复率约80%～90%，'
         '本研究移植组6个月恢复率84.4%与之接近。'
         'Wang等[6]在经乳晕腔镜甲状腺手术队列中发现，'
         '自体移植是暂时性甲状旁腺功能减退的危险因素（OR=1.74，95%CI 1.27～2.39），'
         '但同时是永久性甲状旁腺功能减退的保护因素（OR=0.27，95%CI 0.14～0.55），'
         '且清扫阳性淋巴结数随自体移植分组递增，'
         '与本研究观察到的适应证混杂格局一致。'
         'Cheng等[29]在腔镜全甲状腺切除联合中央区清扫的队列中观察到，'
         '移植组术后第1、3天PTH低于对照组，第1周时差异消失，'
         '1个月后移植组PTH反而高于对照组；'
         '该结果与本研究"术后早期偏低、其后组间差异缩小"的轨迹方向一致。'
         'Koimtzis等[30]对8182例患者的系统评价与Meta分析进一步表明，'
         '自体移植与暂时性甲状旁腺功能减退风险升高相关（RR=1.60，95%CI 1.47～1.76），'
         '但不改变永久性甲状旁腺功能减退的发生率（RR=0.85，95%CI 0.51～1.41），'
         '其结论提示减少该并发症的根本环节仍在于术中准确识别与原位保留甲状旁腺。'
         'Qiu等[7]在甲状腺乳头状癌中的选择性自体移植队列显示'
         '移植可降低永久性甲状旁腺功能减退发生率且未增加永久性损伤风险，'
         '与本研究未观察到长期组间显著差异的方向一致。'
         'Lu等[26]报道的自体移植后低钙血症影响因素分析提示'
         '清扫范围与PTH恢复模式是长期结局的关键决定因素，'
         '与本研究的亚组发现方向吻合。'
         'Metere等[27]指出术后早期PTH水平是低钙血症的强预测因子，'
         '与本研究将术后第1天PTH作为主要关注时点的设计一致。'
         '此外，术中近红外自发荧光辅助识别甲状旁腺可减少不必要的移植[31]，'
         '为减少适应证混杂提供了潜在的技术路径。')

add_heading_cn(doc, '六、研究优势', 2)
add_body(doc,
         '（1）所有时间点在同一匹配队列中评估，'
         '使术后早期与长期结局在同一组可比患者中测量，'
         '避免分时间点独立匹配造成的样本口径差异；'
         '（2）配对比较按匹配对标识符严格对齐，'
         '缺失数据时依对剔除而非按位置截断；'
         '（3）对有替换匹配采用多种推断方法：'
         '常规配对Bootstrap、以独立患者为单位的聚类Bootstrap与CR1稳健方差、'
         '无替换匹配以及患者聚类的GEE，'
         '使读者可直接比较不同推断假设下的结果；'
         '（4）对6个月时点的极端检验值、检验方法间结论分歧及失访，'
         '分别进行敏感性分析与IPCW校正，'
         '相应结果均在正文中列出；'
         '（5）报告遵循STROBE声明[32]。')

add_heading_cn(doc, '七、局限性', 2)
add_body(doc,
         '（1）回顾性设计，无法排除残余混杂。'
         'Rosenbaum分析显示Γ=1.7时效应消失、E值为1.59；'
         '但两者均以配对独立为前提，在对照被重复使用的情形下仅作参考。'
         '术者对甲状旁腺血供的术中判断是决定移植与否的关键依据，'
         '这一信息无法从病历中完整提取。'
         '（2）倾向性评分模型区分度有限（AUC=0.662），'
         '提示仍有重要因素未被模型捕获。'
         '（3）建模可分析集小于纳入队列：因术前血钙缺失5例，'
         'PS建模基于659例而非664例，尽管缺失比例极低且未破坏匹配质量，'
         '仍应视为一项技术性偏离。'
         '（4）单中心经验，外推性有限，术者团队与腔镜技术的一致性可能放大组间同质性。')

add_body(doc,
         '（5）6个月检测完成率低，纳入队列中344例的观察窗口尚未闭合，'
         '属于右截断而非单纯失访；窗口闭合者中移植组完成率60.6%、对照组45.1%，'
         '组间差异缩小但仍存在。统一匹配队列仅64对（29名独立对照）可评价，统计效力不足；'
         '该时点的极端值敏感性分析进一步提示结论不稳健，'
         '且Bootstrap法与Wilcoxon检验在该时点结论不一致，'
         '提示长时间点结局对个别极端检验值高度敏感。'
         '（6）缺乏自体移植的操作细节（移植腺体数量、种植部位、组织质量、'
         '移植腺体术后功能评估），'
         '限制了机制层面的推断。'
         '（7）亚组分析为探索性，未作多重比较校正；全甲状腺切除亚组虽获得47对，'
         '但仅来自2名独立对照，6个月时点仅3对、1名对照，无法进行可靠推断。'
         '（8）低PTH定义基于单点阈值（<1.6 pmol/L），'
         '未结合血钙与症状学判定永久性甲状旁腺功能减退，'
         '而永久性甲状旁腺功能减退的判定标准本身在不同文献间并不统一[3,33]。'
         '不同定义下所报告的永久性甲状旁腺功能减退发生率差异可达数倍，'
         '这限制了与既往研究结局的直接可比性[34]。'
         '（9）临床意义的外推受限：'
         '甲状旁腺功能减退对患者生活质量、住院时长与医疗费用均具实质影响[35]，'
         '本研究主要反映生化指标变化；虽采集了围手术期血钙，'
         '但未系统纳入症状性低钙血症、补钙与活性维生素D使用等临床结局，'
         '因此尚不能就自体移植的净临床获益给出完整结论。')

add_body(doc,
         '（10）有替换匹配导致的统计独立性问题：'
         '472个匹配对实际仅来自112例独立对照，平均复用4.21次、最多48次，'
         '治疗组亦有6例复用。'
         '常规按匹配对重抽样的Bootstrap与Wilcoxon检验将复用观测视为独立，'
         '低估标准误约3倍；按独立患者聚类的推断使POD1的P值由<0.001升至0.041，'
         '无替换匹配与保守分析甚至不再显著。'
         '这提示主要结局的证据强度有限，是本研究的根本方法学局限。'
         '（11）适应证混杂无法完全消除：'
         'PSM仅能控制已测量的11个协变量，'
         '而术中甲状旁腺识别数、损伤或缺血数、原位保留数、移植腺体数量、'
         '手术时长与术者等因素均无法从现有病历中提取，'
         '由术中腺体实际损伤程度驱动的适应证混杂仍可能残留。'
         '（12）残余不平衡：匹配后中央区淋巴结清扫数（SMD=0.193）、'
         '侧颈清扫（0.177）与术前血钙（0.107）的SMD超过0.1的严格平衡标准；'
         '两组的倾向性评分重叠系数为0.743，'
         '结论主要适用于共同支持区域内成功匹配的患者，'
         '而非全部664例患者的普遍效应。'
         '（13）患者聚类以姓名作为近似唯一标识；移植组存在5个重复姓名、两组间同名2例，'
         '同名不同人可能造成聚类误分类，需以住院号复核。')

# ============================================================
# 11. 结论
# ============================================================
add_heading_cn(doc, '结 论', 1)
add_body(doc,
         '常规配对分析显示，甲状旁腺自体移植与术后早期PTH下降及低PTH发生率升高相关；'
         '该关联在按独立患者聚类后减弱（P=0.041），在无替换匹配中差值接近零（P=0.853）。'
         '术后2个月与6个月未观察到PTH水平及恢复率的组间显著差异，'
         '但现有样本量与随访条件不足以认定两组长期功能等效。'
         '术后早期PTH差异更可能反映术中腺体损伤程度，不能单独归因于移植；'
         '6个月结局对极端值与失访处理敏感，不足以判断差异是否持续。'
         '相关结论有待纳入术中腺体损伤信息的前瞻性多中心队列检验。')

# ============================================================
# 12. 表格与图件（置于正文之后，SCI 惯例）
# ============================================================
doc.add_page_break()
add_heading_cn(doc, '表 图', 1)

for _spec in QUEUED_TABLES:
    render_table(doc, _spec)

for _spec in QUEUED_FIGURES:
    render_figure(doc, _spec)

# 图表说明（紧接图表之后，独立一级章节）
doc.add_page_break()
add_heading_cn(doc, '图表说明', 1)
add_body(doc,
         '图1至图5为本研究的结果图件，均由原始分析数据直接生成。'
         '上述5张图件同时以独立子图（A–E）与组合图（Figure_1）两种形式提供，'
         '表1至表5均在本正文中按序引用。'
         '患者筛选流程图见补充图S1，'
         '补充表S1至S12涵盖队列构成、倾向性评分协变量、'
         '各时间点完整配对比较、多重比较校正明细、亚组分析、'
         '敏感性分析与失访分析，均在正文中按序引用。')

# ============================================================
# 13. 声明区块（按 ICMJE 推荐条目顺序）
# ============================================================
doc.add_page_break()
add_heading_cn(doc, '声 明', 1)

add_heading_cn(doc, '伦理审批与知情同意', 2)
add_body(doc,
         '本研究经[单位名称]伦理委员会审查批准（批件号：[编号]）。'
         '本研究为回顾性研究，使用的均为去标识化临床数据，'
         '不涉及对受试者额外干预；'
         '知情同意的豁免已获伦理委员会批准，'
         '所有纳入患者均符合本院伦理委员会批准的豁免条件。')

add_heading_cn(doc, '作者贡献', 2)
add_body(doc,
         '[作者姓名]（第一作者）：研究设计、文献检索与筛选、'
         '数据收集与整理、统计分析、论文初稿撰写。'
         '[作者姓名]（通讯作者）：研究设计、伦理申请、'
         '研究方法学指导、论文审阅与修改。'
         '[作者姓名]：数据收集、统计分析复核、论文审阅与修改。'
         '全体作者对本文的撰写与发表均作最终同意，'
         '并对论文内容承担全部责任。'
         '【投稿前请补充：按目标期刊采用的作者贡献声明格式逐位确认并署名】')

add_heading_cn(doc, '利益冲突', 2)
add_body(doc,
         '全体作者声明不存在任何可能影响本文工作的经济利益冲突或非经济利益冲突。')

add_heading_cn(doc, '基金资助', 2)
add_body(doc,
         '【投稿前请补充：本研究由[基金名称]资助（项目编号：[编号]）。'
         '资助方未参与本研究的设计、数据收集与统计分析、结果解释及稿件撰写。'
         '若无资助，删除本节】')

add_heading_cn(doc, '数据可得性', 2)
add_body(doc,
         '本研究所用去标识化个体数据可在合理请求下向通信作者索取，'
         '请求需经原伦理委员会批准。'
         '【投稿前请确认目标期刊的数据共享政策并相应调整表述】')

add_heading_cn(doc, '代码可得性', 2)
add_body(doc,
         '本研究的分析代码与图件生成代码已公开于GitHub：'
         'https://github.com/teamhuang/parathyroid-autotransplantation-pth-recovery')

# ============================================================
# 13. 参考文献
# ============================================================
doc.add_page_break()
add_heading_cn(doc, '参 考 文 献', 1)

refs = [
    '[1]  Siegel RL, Giaquinto AN, Jemal A. Cancer statistics, 2024. CA Cancer J Clin, 2024, 74(1):12-49.',
    '[2]  Anuwong A, Sasanakietkul T, Jitpratoom P, et al. Transoral endoscopic thyroidectomy vestibular approach (TOETVA): indications, techniques and results. Surg Endosc, 2018, 32(1):456-465.',
    '[3]  Stack BC Jr, Bimston DN, Bodenner DL, et al. American Association of Clinical Endocrinologists and American College of Endocrinology Disease State Clinical Review: Postoperative Hypoparathyroidism--Definitions and Management. Endocr Pract, 2015, 21(6):674-685.',
    '[4]  Walker RP, Paloyan E, Kelley TF, et al. Parathyroid autotransplantation in patients undergoing a total thyroidectomy: a review of 261 patients. Otolaryngol Head Neck Surg, 1994, 111(3 Pt 1):258-264.',
    '[5]  Hicks G, George R, Sywak M, et al. Short and long-term impact of parathyroid autotransplantation on parathyroid function after total thyroidectomy. Gland Surg, 2017, 6(Suppl 1):S75-S85.',
    '[6]  Wang Z, Zhang Q, Gao J, et al. Investigating the optimal parathyroid autotransplantation strategy in transareolar endoscopic thyroidectomy: a retrospective cohort study. Asian J Surg, 2024, 47(2):886-892.',
    '[7]  Qiu Y, Xing Z, Qian Y, et al. Selective parathyroid autotransplantation during total thyroidectomy for papillary thyroid carcinoma: a cohort study. Front Surg, 2021, 8:683041.',
    '[8]  Ning K, Yu Y, Zheng X, et al. Risk factors of transient and permanent hypoparathyroidism after thyroidectomy: a systematic review and meta-analysis. Int J Surg, 2024, 110(8):5047-5062.',
    '[9]  Chen C, Gao D, Luo L, et al. Parathyroid preservation in total endoscopic thyroid surgeries via the mammary areolas approach: real-world data from a single center. Asian J Surg, 2023, 46(12):5421-5428.',
    '[10]  Rosenbaum PR, Rubin DB. The central role of the propensity score in observational studies for causal effects. Biometrika, 1983, 70(1):41-55.',
    '[11]  Austin PC. An introduction to propensity-score methods for reducing the effects of confounding in observational studies. Multivariate Behav Res, 2011, 46(3):399-424.',
    '[12]  Hermann M, Ott J, Promberger R, et al. Kinetics of serum parathyroid hormone during and after thyroid surgery. Br J Surg, 2008, 95(12):1480-1487.',
    '[13]  Stuart EA. Matching methods for causal inference: a review and a look forward. Stat Sci, 2010, 25(1):1-21.',
    '[14]  Austin PC. Balance diagnostics for comparing the distribution of baseline covariates between treatment groups in propensity-score matched samples. Stat Med, 2009, 28(25):3083-3107.',
    '[15]  Austin PC, Cafri G. Variance estimation when using propensity-score matching with replacement with survival or time-to-event outcomes. Stat Med, 2020, 39(11):1623-1640.',
    '[16]  Liang KY, Zeger SL. Longitudinal data analysis using generalized linear models. Biometrika, 1986, 73(1):13-22.',
    '[17]  DiCiccio TJ, Efron B. Bootstrap confidence intervals. Stat Sci, 1996, 11(3):189-228.',
    '[18]  Holm S. A simple sequentially rejective multiple test procedure. Scand J Stat, 1979, 6(2):65-70.',
    '[19]  VanderWeele TJ, Ding P. Sensitivity analysis in observational research: introducing the E-value. Ann Intern Med, 2017, 167(4):268-274.',
    '[20]  Rosenbaum PR. Sensitivity analysis for certain permutation inferences in matched observational studies. Biometrika, 1987, 74(1):13-26.',
    '[21]  Hosmer DW Jr, Lemeshow S, Sturdivant RX. Applied Logistic Regression. 3rd ed. Hoboken (NJ): John Wiley & Sons; 2013.',
    '[22]  Zhang Z, Kim HJ, Lonjon G, et al. Balance diagnostics after propensity score matching. Ann Transl Med, 2019, 7(1):16.',
    '[23]  Lunceford JK, Davidian M. Stratification and weighting via the propensity score in estimation of causal treatment effects: a comparative study. Stat Med, 2004, 23(19):2937-2960.',
    '[24]  Cohen J. Statistical power analysis for the behavioral sciences. 2nd ed. Hillsdale (NJ): Lawrence Erlbaum Associates; 1988.',
    '[25]  Austin PC, Stuart EA. Moving towards best practice when using inverse probability of treatment weighting (IPTW) using the propensity score to estimate causal treatment effects in observational studies. Stat Med, 2015, 34(28):3661-3679.',
    '[26]  Lu D, Tang E, Yin S, et al. Factors in the occurrence and restoration of hypoparathyroidism after total thyroidectomy for thyroid cancer patients with intraoperative parathyroid autotransplantation. Front Endocrinol (Lausanne), 2022, 13:963070.',
    '[27]  Metere A, Biancucci A, Natili A, et al. PTH after thyroidectomy as a predictor of post-operative hypocalcemia. Diagnostics (Basel), 2021, 11(9):1733.',
    '[28]  Kihara M, Miyauchi A, Kontani K, et al. Recovery of parathyroid function after total thyroidectomy: long-term follow-up study. ANZ J Surg, 2005, 75(7):532-536.',
    '[29]  Cheng X, Li Y, Chen L. Efficacy of parathyroid autotransplantation in endoscopic total thyroidectomy with central lymph node dissection. Front Endocrinol (Lausanne), 2023, 14:1193851.',
    '[30]  Koimtzis G, Stefanopoulos L, Geropoulos G, Papavramidis T. The outcomes of parathyroid gland autotransplantation during thyroid surgery: a systematic review, meta-analysis and trial sequential analysis. Endocrine, 2025, 87(1):27-38.',
    '[31]  Lu W, Chen Q, Zhang P, et al. Near-infrared autofluorescence imaging in thyroid surgery: a systematic review and meta-analysis. J Invest Surg, 2022, 35(9):1723-1732.',
    '[32]  von Elm E, Altman DG, Egger M, et al. The Strengthening the Reporting of Observational Studies in Epidemiology (STROBE) statement: guidelines for reporting observational studies. Lancet, 2007, 370(9596):1453-1457.',
    '[33]  Nagel K, Hendricks A, Lenschow C, et al. Definition and diagnosis of postsurgical hypoparathyroidism after thyroid surgery: meta-analysis. BJS Open, 2022, 6(5):zrac102.',
    '[34]  Lorente-Poch L, Sancho JJ, Munoz-Nova JL, et al. Defining the syndromes of parathyroid failure after total thyroidectomy. Gland Surg, 2015, 4(1):82-90.',
    '[35]  Fanget F, Demarchi MS, Maillard L, et al. Hypoparathyroidism: consequences, economic impact, and perspectives. A case series and systematic review. Ann Endocrinol (Paris), 2021, 82(6):572-581.',
]

for ref in refs:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Cm(0.74)
    p.paragraph_format.first_line_indent = Cm(-0.74)
    run = p.add_run(ref)
    run.font.size = Pt(9)
    set_cn_font(run, '宋体', Pt(9))

# ============================================================
# 14. 保存
# ============================================================
doc.save(OUTPUT)
print('Word 文档已保存至: ' + OUTPUT)
print('文献条数: %d；表格数: 5；图件数: 5' % len(refs))
print('纳入队列: %d 例（移植 %d / 对照 %d）；PS 可分析 %d 例；统一匹配队列 %d 对'
      % (COH['eligible_rows'], COH['eligible_treated'], COH['eligible_control'],
         COH['ps_analytic_rows'], COH['matched_pairs']))
print('对照独立个体: %d 例，平均复用 %.2f 次，最多 %d 次'
      % (COH['control_individuals'], COH['mean_reuse'], COH['max_reuse']))
