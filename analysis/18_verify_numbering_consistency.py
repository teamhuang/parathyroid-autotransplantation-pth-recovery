#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
18_verify_numbering_consistency.py

手稿全文编号一致性自动核查（任务 #17）

核查项：
  A. 参考文献：正文首次出现顺序 = 1..N 连续；无未引用项；无越界引用；
     作者姓与编号零错配。
  B. 图表编号：正文引用的 表N / 图N 必须存在；所有图表须在正文中至少被引用一次。
  C. 补充材料：主稿正文须对每个补充表 S1..S9 与补充图 S1 建立交叉引用。
  D. 子图编号：panel_A..panel_E 与 figures/combined/Figure_1 对应，文件齐备。
  E. 图题自足性：图题中不得出现 [n] 形式的文献引用。

实现要点：用 ast 解析源码，只取字符串字面量（ast.Constant），从而把
doc.sections[0] 之类的代码下标与真正的文献引用 [n] 区分开。

输出：控制台核查表 + 机器可读 JSON（analysis/numbering_audit.json）
"""

import ast
import json
import os
import re

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)
SRC = os.path.join(BASE, '10_create_docx_windows.py')
SUPP = os.path.join(BASE, '17_create_supplementary.py')
OUT_JSON = os.path.join(BASE, 'numbering_audit.json')

# ---------------------------------------------------------------- 源码解析
with open(SRC, encoding='utf-8') as f:
    SRC_TEXT = f.read()
with open(SUPP, encoding='utf-8') as f:
    SUPP_TEXT = f.read()


def literal_strings(text):
    """用 ast 提取源码中所有字符串字面量，按行号排序恢复源码顺序。

    好处：代码中的下标（doc.sections[0]）不会进入文本，而正文里的
    文献引用 [1]、[2,3] 会以字符串形式被完整保留。
    """
    try:
        tree = ast.parse(text)
    except SyntaxError:
        return '\n'.join(re.findall(r"'([^'\\]*)'", text))
    pairs = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Constant) and isinstance(node.value, str):
            pairs.append((getattr(node, 'lineno', 0), node.value))
    pairs.sort(key=lambda x: x[0])
    return '\n'.join(v for _, v in pairs)


BODY_LIT = literal_strings(SRC_TEXT)
SUPP_LIT = literal_strings(SUPP_TEXT)

# 主稿正文 = 参考文献列表之前的全部字符串字面量（排除 refs 列表本身，
# 否则 "[9]  Chen C, ..." 这类条目会被当作正文引用）。
_refs_pos = SRC_TEXT.find('\nrefs = [')
BODY_SRC_TEXT = SRC_TEXT[:_refs_pos] if _refs_pos > 0 else SRC_TEXT
BODY_LIT = literal_strings(BODY_SRC_TEXT)

# 参考文献清单：从 refs 列表字面量精确提取
ref_map = {}
m_refs = re.search(r"refs\s*=\s*\[(.*?)\n\]", SRC_TEXT, re.S)
if m_refs:
    _blk = m_refs.group(1) + '\n'
    for n, t in re.findall(r"'\[(\d+)\]\s+(.*?)',?\s*\n", _blk):
        ref_map[int(n)] = t.strip().rstrip(",")
REF_MAX = max(ref_map) if ref_map else 0

# ---------------------------------------------------------------- A 参考文献
cite_pat = re.compile(r'\[(\d+(?:\s*[,，]\s*\d+)*)\]')
first_order = []
all_cites = []
for m in cite_pat.finditer(BODY_LIT):
    nums = [int(x) for x in re.findall(r'\d+', m.group(1))]
    all_cites.extend(nums)
    for n in nums:
        if n not in first_order:
            first_order.append(n)

A = {
    'n_refs': len(ref_map),
    'ref_numbers_contiguous': sorted(ref_map) == list(range(1, len(ref_map) + 1)),
    'first_appearance_order': first_order,
    'first_order_is_1_to_n': first_order == list(range(1, len(ref_map) + 1)),
    'uncited_refs': sorted(set(ref_map) - set(all_cites)),
    'cited_but_missing': sorted(set(all_cites) - set(ref_map)),
    'out_of_range_cites': sorted(n for n in all_cites if n > REF_MAX),
}

# 主题一致性：人工锚点表。
# 每条文献在正文首次引用处必须出现其论述主题对应的中文关键词（任一命中即可）。
# 该表由作者逐条核对正文语境后确定，用于捕捉"编号与文献内容错配"。
TOPIC_ANCHORS = {
    1: ['发病率', '甲状腺癌'],
    2: ['腔镜', '腔镜甲状腺'],
    3: ['甲状旁腺功能减退', '暂时性', '永久性'],
    4: ['自体移植', '胸锁乳突肌'],
    5: ['自体移植', '永久性'],
    6: ['自体移植', '腔镜'],
    7: ['选择性自体移植', '乳头状癌'],
    8: ['解剖暴露', '功能保护'],
    9: ['解剖暴露', '功能保护'],
    10: ['选择偏倚', '混杂', '倾向性评分'],
    11: ['倾向性评分', 'Logistic'],
    12: ['动力学', '轨迹', '恢复轨迹'],
    13: ['方法学挑战', '混杂', '可比'],
    14: ['标准化均数差', 'SMD', '平衡'],
    15: ['方差估计', '重复使用', '加权标准误'],
    16: ['广义估计方程', 'GEE', '交互'],
    17: ['Bootstrap', '重抽样'],
    18: ['Holm', '多重比较'],
    19: ['未测量混杂敏感性分析', 'E值', 'E-value', '混杂强度'],
    20: ['未测量混杂敏感性分析', 'Rosenbaum', '边界', '敏感性分析'],
    21: ['拟合优度', 'Hosmer', 'AUC', 'Brier'],
    22: ['Love plot', 'SMD'],
    23: ['重复使用', '加权'],
    24: ['Cohen', '效应量'],
    25: ['逆概率加权', 'IPW'],
    26: ['术中', '清扫范围', '归因'],
    27: ['预测因子', '术后早期PTH', '低钙血症'],
    28: ['Kihara', '恢复率'],
    29: ['Cheng', '中央区清扫', '腔镜全甲状腺切除'],
    30: ['Koimtzis', '系统评价', 'Meta'],
    31: ['近红外', '自发荧光', '荧光'],
    32: ['STROBE', '报告规范'],
    33: ['判定标准', '永久性', '低PTH定义'],
    34: ['结局', '可比性', '定义'],
    35: ['生活质量', '住院时长', '医疗费用', '经济'],
}
mis = []
for n in first_order:
    if n not in ref_map:
        continue
    anchors = TOPIC_ANCHORS.get(n)
    if not anchors:
        mis.append({'ref': n, 'issue': '缺少主题锚点定义'})
        continue
    # 定位该文献首次出现的引用标记（必须整组匹配，不能用 find('[2' 误命中 [21]）
    hit = None
    for m in cite_pat.finditer(BODY_LIT):
        if n in [int(x) for x in re.findall(r'\d+', m.group(1))]:
            hit = m
            break
    if hit is None:
        continue
    window = BODY_LIT[max(0, hit.start() - 500): hit.end() + 500]
    if not any(a in window for a in anchors):
        mis.append({'ref': n, 'first_author': ref_map[n].split(',')[0].strip(),
                    'expected_anchor': anchors,
                    'context': window[:260]})
A['topic_context_mismatch'] = mis

# ---------------------------------------------------------------- B 图表编号
defined_tables = []
defined_figures = []
for node in ast.walk(ast.parse(SRC_TEXT)):
    if not isinstance(node, ast.Call):
        continue
    name = getattr(node.func, 'id', None)
    if name == 'add_table' and len(node.args) >= 4:
        a = node.args[3]
        if isinstance(a, ast.Constant) and isinstance(a.value, int):
            defined_tables.append(a.value)
    if name == 'add_figure' and len(node.args) >= 3:
        a = node.args[2]
        if isinstance(a, ast.Constant) and str(a.value).isdigit():
            defined_figures.append(int(a.value))
defined_tables = sorted(set(defined_tables))
defined_figures = sorted(set(defined_figures))

note_pos = BODY_LIT.find('图表说明')
body_main = BODY_LIT[:note_pos] if note_pos > 0 else BODY_LIT
cited_tables_main = sorted(set(int(x) for x in re.findall(r'表\s*([1-9])', body_main)))
cited_figures_main = sorted(set(int(x) for x in re.findall(r'图\s*([1-9])', body_main)))

B = {
    'defined_tables': defined_tables,
    'defined_figures': defined_figures,
    'cited_tables': cited_tables_main,
    'cited_figures': cited_figures_main,
    'tables_not_cited': [t for t in defined_tables if t not in cited_tables_main],
    'figures_not_cited': [f for f in defined_figures if f not in cited_figures_main],
    'table_refs_out_of_range': [t for t in cited_tables_main if t not in defined_tables],
    'figure_refs_out_of_range': [f for f in cited_figures_main if f not in defined_figures],
}

# ---------------------------------------------------------------- C 补充材料
sup_tbl_nums = []
for node in ast.walk(ast.parse(SUPP_TEXT)):
    if not isinstance(node, ast.Call):
        continue
    if getattr(node.func, 'id', None) == 'add_table' and len(node.args) >= 4:
        a = node.args[3]
        if isinstance(a, ast.Constant) and isinstance(a.value, int):
            sup_tbl_nums.append(a.value)
bt = SUPP_TEXT[SUPP_TEXT.find('def build_tables'):]
sup_tbl_nums += [int(x) for x in re.findall(r",\s*(\d+),\s*\n?\s*'[^']+'", bt)]
sup_tbl_nums = sorted(set(sup_tbl_nums))

sup_fig_nums = sorted(set(int(x) for x in re.findall(r'补充图\s*S(\d+)', SUPP_LIT)))

cited_sup_tables = sorted(set(int(x) for x in re.findall(r'补充表\s*S(\d+)', BODY_LIT)))
cited_sup_figs = sorted(set(int(x) for x in re.findall(r'补充图\s*S(\d+)', BODY_LIT)))

C = {
    'supplementary_tables_defined': sup_tbl_nums,
    'supplementary_figures_defined': sup_fig_nums,
    'supplementary_tables_cited_in_main': cited_sup_tables,
    'supplementary_figures_cited_in_main': cited_sup_figs,
    'sup_tables_not_cited': [t for t in sup_tbl_nums if t not in cited_sup_tables],
    'sup_figs_not_cited': [f for f in sup_fig_nums if f not in cited_sup_figs],
    'sup_cites_without_definition': [t for t in cited_sup_tables if t not in sup_tbl_nums],
}

# ---------------------------------------------------------------- D 子图
PANEL_SRC = os.path.join(ROOT, 'figures', 'source', 'plot_figure1.py')
panels = []
if os.path.exists(PANEL_SRC):
    with open(PANEL_SRC, encoding='utf-8') as f:
        ptext = f.read()
    panels = re.findall(r"\('(panel_[A-E])'", ptext)
comb_dir = os.path.join(ROOT, 'figures', 'combined')
D = {
    'panels_defined': panels,
    'panel_png_present': [p for p in panels
                          if os.path.exists(os.path.join(ROOT, 'figures', 'panels', p + '.png'))],
    'panel_pdf_present': [p for p in panels
                          if os.path.exists(os.path.join(ROOT, 'figures', 'panels', p + '.pdf'))],
    'combined_pdf_present': os.path.exists(os.path.join(comb_dir, 'Figure_1.pdf')),
    'combined_png_present': os.path.exists(os.path.join(comb_dir, 'Figure_1.png')),
}

panel_decl = {}
fig_caption_text = {}
for node in ast.walk(ast.parse(SRC_TEXT)):
    if not isinstance(node, ast.Call):
        continue
    if getattr(node.func, 'id', None) != 'add_figure':
        continue
    if len(node.args) < 4:
        continue
    num = int(node.args[2].value)
    cap = literal_strings(ast.get_source_segment(SRC_TEXT, node.args[3]) or '')
    note = ''
    for kw in node.keywords:
        if kw.arg == 'note':
            note = literal_strings(ast.get_source_segment(SRC_TEXT, kw.value) or '')
    fig_caption_text[num] = {'caption': cap, 'note': note}
    pm = re.search(r'Panel\s+([A-E])\s+of\s+Figure\s+1', cap + ' ' + note)
    if pm:
        panel_decl[num] = pm.group(1)
D['figure_to_panel_declaration'] = panel_decl
# 规范更新：图注不再携带 "Panel X of Figure 1 in the combined figure" 工作流残留，
# 改为检查图注未声明面板归属，同时独立子图 A-E 文件齐备（见上方检查）。
D['panel_residue_absent'] = (not panel_decl
                             and not any('figures/combined' in d['caption'] + d['note']
                                         for d in fig_caption_text.values()))

# ---------------------------------------------------------------- E 图题规范
caption_viol = []
for num, d in fig_caption_text.items():
    if re.search(r"\[\d+\]", d['caption']):
        caption_viol.append({'figure': num, 'snippet': d['caption'][:150]})
E = {'figure_captions_with_bracket_citations': caption_viol}

# ---------------------------------------------------------------- 汇总
report = {'references': A, 'tables_figures': B, 'supplementary': C,
          'panels': D, 'captions': E}

FAIL = []


def check(name, ok, detail=''):
    print('  [%s] %s%s' % ('PASS' if ok else 'FAIL', name,
                            ('  -> ' + str(detail)) if detail else ''))
    if not ok:
        FAIL.append(name + ('' if not detail else ': ' + str(detail)))


print('=' * 74)
print('手稿全文编号一致性核查')
print('=' * 74)

print('\n[A] 参考文献体系')
check('参考文献条数 = %d' % A['n_refs'], A['n_refs'] >= 30)
check('参考文献编号连续（1..N）', A['ref_numbers_contiguous'])
check('正文首次出现顺序 = 1..N', A['first_order_is_1_to_n'], A['first_appearance_order'])
check('无未被引用的文献', not A['uncited_refs'], A['uncited_refs'])
check('无引用了但缺失的文献', not A['cited_but_missing'], A['cited_but_missing'])
check('无越界引用编号', not A['out_of_range_cites'], A['out_of_range_cites'])
check('文献主题与引用上下文一致', not A['topic_context_mismatch'],
      A['topic_context_mismatch'][:5])

print('\n[B] 图表编号')
check('已定义表 %s' % B['defined_tables'], len(B['defined_tables']) > 0)
check('已定义图 %s' % B['defined_figures'], len(B['defined_figures']) > 0)
check('所有表均被正文引用', not B['tables_not_cited'], B['tables_not_cited'])
check('所有图均被正文引用', not B['figures_not_cited'], B['figures_not_cited'])
check('无越界表引用', not B['table_refs_out_of_range'], B['table_refs_out_of_range'])
check('无越界图引用', not B['figure_refs_out_of_range'], B['figure_refs_out_of_range'])

print('\n[C] 补充材料交叉引用')
check('补充表定义 %s' % C['supplementary_tables_defined'],
      len(C['supplementary_tables_defined']) > 0)
check('补充图定义 %s' % C['supplementary_figures_defined'],
      len(C['supplementary_figures_defined']) > 0)
check('补充表均被主稿引用', not C['sup_tables_not_cited'], C['sup_tables_not_cited'])
check('补充图被主稿引用', not C['sup_figs_not_cited'], C['sup_figs_not_cited'])
check('无引用了但未定义的补充表', not C['sup_cites_without_definition'],
      C['sup_cites_without_definition'])

print('\n[D] 子图与组合图')
check('独立子图定义 %d 个' % len(D['panels_defined']), len(D['panels_defined']) == 5)
check('全部独立子图 PNG 存在', len(D['panel_png_present']) == len(D['panels_defined']))
check('全部独立子图 PDF 存在', len(D['panel_pdf_present']) == len(D['panels_defined']))
check('组合图 PDF 存在', D['combined_pdf_present'])
check('组合图 PNG 存在', D['combined_png_present'])
check('图注无组合图工作流残留', D['panel_residue_absent'],
      D['figure_to_panel_declaration'])

print('\n[E] 图题规范')
check('图题中无 [n] 文献引用', not E['figure_captions_with_bracket_citations'],
      E['figure_captions_with_bracket_citations'])

print('\n' + '=' * 74)
if FAIL:
    print('核查结果：%d 项未通过' % len(FAIL))
    for x in FAIL:
        print('   - ' + x)
else:
    print('核查结果：全部通过')
print('=' * 74)

with open(OUT_JSON, 'w', encoding='utf-8') as f:
    json.dump(report, f, ensure_ascii=False, indent=2)
print('机器可读报告: %s' % OUT_JSON)
