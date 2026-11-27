"""
最终交付校验脚本
校验项：
  1. 文档基本结构（段落数、表格数、图片数、章节完整性）
  2. 表格编号连续性、图编号连续性
  3. 参考文献编号连续、无重复、正文引用全覆盖无越界
  4. SCI 规范化新增内容存在性检查（题名页/缩略语表/声明区块/STROBE 等）
  5. 关键数值与权威数值文件一致性
  6. 字体设置（东亚字体）
"""
import re
import json
import os
from docx import Document
from docx.shared import Pt

DOCX = 'F:/甲状腺 龙进/另一篇/甲状旁腺自体移植_论文_完整版.docx'
NUMJSON = 'F:/甲状腺 龙进/另一篇/analysis/authoritative_numbers.json'

doc = Document(DOCX)
N = json.load(open(NUMJSON, encoding='utf-8'))

paras = [p.text for p in doc.paragraphs]
# 全文 = 段落 + 表格单元格（表格数值同样需要参与一致性核对）
table_cells = []
for t in doc.tables:
    for r in t.rows:
        for c in r.cells:
            table_cells.append(c.text)
full_text = '\n'.join(paras) + '\n' + '\n'.join(table_cells)
print('=' * 74)
print('1. 文档基本结构')
print('=' * 74)
print(f'  段落数        : {len(doc.paragraphs)}')
print(f'  表格数        : {len(doc.tables)}')
imgs = doc.part.package.image_parts
print(f'  内嵌图片数    : {len(imgs)}')
print(f'  文件大小      : {os.path.getsize(DOCX) / 1024:.0f} KB')

# 章节
print()
print('=' * 74)
print('2. 章节完整性')
print('=' * 74)
required_sections = [
    '摘 要', '引 言', '资 料 与 方 法', '结 果', '讨 论', '结 论', '声 明', '参 考 文 献',
]
for s in required_sections:
    ok = any(p.strip() == s for p in paras)
    print(f'  {"✓" if ok else "✗"} {s}')
# 缩略语表以表题形式出现于文末"表 图"章节
_ok = any(p.strip().startswith('表1') and '缩略语' in p for p in paras)
print(f'  {"✓" if _ok else "✗"} 缩略语表')

# 表格与图
print()
print('=' * 74)
print('3. 图表编号连续性')
print('=' * 74)
tbl_nums = []
for p in paras:
    m = re.match(r'^表(\d+)\s', p.strip())
    if m:
        tbl_nums.append(int(m.group(1)))
print(f'  表编号: {tbl_nums}  连续={tbl_nums == list(range(1, len(tbl_nums)+1))}')

fig_nums = []
for p in paras:
    m = re.match(r'^图(\d+)\s', p.strip())
    if m:
        fig_nums.append(int(m.group(1)))
print(f'  图编号: {fig_nums}  连续={fig_nums == list(range(1, len(fig_nums)+1))}')

# 表内数据核对
print()
print('=' * 74)
print('4. 表格行列与数据抽查')
print('=' * 74)
for i, t in enumerate(doc.tables, 1):
    hdr = ' | '.join(c.text.strip() for c in t.rows[0].cells)
    print(f'  表{i}: {len(t.rows)}行 x {len(t.columns)}列  表头: {hdr[:70]}')

# 表2 基线抽查
t2 = doc.tables[1]
print()
print('  表2 基线抽查:')
for r in t2.rows[1:6]:
    print('   ', ' | '.join(c.text.strip() for c in r.cells))

# 表3 PTH 抽查
t3 = doc.tables[2]
print()
print('  表3 PTH抽查:')
for r in t3.rows:
    print('   ', ' | '.join(c.text.strip() for c in r.cells))

# 参考文献
print()
print('=' * 74)
print('5. 参考文献校验')
print('=' * 74)
refs = [p.strip() for p in paras if re.match(r'^\[\d+\]\s', p.strip())]
nums = [int(re.match(r'^\[(\d+)\]', r).group(1)) for r in refs]
print(f'  条数: {len(refs)}  编号连续: {nums == list(range(1, len(refs)+1))}')
# 去编号后按"第一作者+年份"判重
key = []
for r in refs:
    body = re.sub(r'^\[\d+\]\s*', '', r)
    author = body.split('.')[0].strip()
    yr = re.search(r'(19|20)\d{2}', body)
    key.append((author, yr.group(0) if yr else ''))
from collections import Counter
dups = {k: v for k, v in Counter(key).items() if v > 1}
print(f'  完全重复条目: {dups if dups else "无"}')

# 正文引用覆盖
body_text = '\n'.join(p for p in paras if not re.match(r'^\[\d+\]\s', p.strip()))
cited = set()
for m in re.finditer(r'\[(\d+(?:,\s*\d+)*)\]', body_text):
    for x in m.group(1).split(','):
        cited.add(int(x.strip()))
print(f'  正文引用覆盖: {len(cited)}/{len(refs)}')
print(f'  越界引用: {sorted(x for x in cited if x > len(refs)) or "无"}')
print(f'  未引用文献: {sorted(set(range(1, len(refs)+1)) - cited) or "无"}')

# SCI 内容
print()
print('=' * 74)
print('6. SCI 规范化内容存在性')
print('=' * 74)
checks = {
    '题名页-英文/副标题': '——一项基于倾向性评分匹配的统一队列研究' in full_text,
    '题名页-通信作者占位': '通信作者' in full_text,
    '题名页-基金/利益冲突/数据可得性': all(k in full_text for k in ['利益冲突', '基金资助', '数据可得性']),
    '结构化摘要-目的/方法/结果/结论': all(k in full_text for k in ['目的', '方法', '结果', '结论']),
    '缩略语表-11条': len(doc.tables) >= 1 and len(doc.tables[0].rows) == 12,
    'STROBE声明': 'STROBE' in full_text,
    '研究注册声明': '研究注册' in full_text,
    '作者贡献声明': '作者贡献' in full_text,
    '伦理与知情同意豁免': '豁免知情同意' in full_text,
    '伦理批件号占位': '批件号' in full_text,
    '统一匹配队列说明': '统一匹配队列' in full_text,
    'pair_id严格对齐声明': 'pair_id' in full_text,
    'Shapiro-Wilk非正态说明': 'Shapiro-Wilk' in full_text,
    'McNemar精确检验': 'McNemar' in full_text,
    'Holm-Bonferroni校正': 'Holm' in full_text,
    'E-value': 'E-value' in full_text or 'E值' in full_text,
    'Rosenbaum边界': 'Rosenbaum' in full_text,
    '极端值敏感性分析': '极端值' in full_text,
    '失访/脱落偏倚分析': '失访' in full_text or '脱落偏倚' in full_text,
    '探索性亚组声明': '探索性' in full_text,
    '研究优势独立小节': '研究优势' in full_text,
    '局限性9条': '（9）' in full_text,
    '适应证混杂论述': '适应证混杂' in full_text,
    '生物学合理性/表面矛盾解释': ('更可能反映术中损伤程度' in full_text
                             or '适应证混杂' in full_text),
    '统计软件版本声明': '3.13' in full_text,
    '统一分析流程声明': ('所有时间点在同一匹配队列中评估' in full_text
                    or '同一匹配队列' in full_text),
    '研究注册与报告规范': 'STROBE' in full_text and '未进行前瞻性研究注册' in full_text,
    'ICMJE声明条目完整': all(k in full_text for k in (
        '伦理审批与知情同意', '作者贡献', '利益冲突', '基金资助',
        '数据可得性', '代码可得性')),
    '补充材料编号级引用': ('补充表S1' in full_text and '补充表S9' in full_text
                          and '补充图S1' in full_text),
    '无AI工作流残留': ('权威数值文件' not in full_text
                       and '单一分析脚本' not in full_text
                       and '审计' not in full_text),
    '图表自足化题注': '缩写：' in full_text or '注：' in full_text,
    '6M方法分歧如实报告': ('Wilcoxon P=0.017' in full_text
                          and '结论不一致' in full_text),
    '极端值剔除后三法一致': ('三种方法在剔除该例后结论一致' in full_text),
    '亚组方法分歧如实报告': ('Wilcoxon检验为P=0.034' in full_text),
}
for k, v in checks.items():
    print(f'  {"✓" if v else "✗"} {k}')

# 数值一致性
print()
print('=' * 74)
print('7. 正文数值 vs 权威数值文件')
print('=' * 74)
num_checks = []
for label, key in [('POD1', 'POD1'), ('2W', '2W'), ('2M', '2M'), ('6M', '6M')]:
    v = N['pth'][key]
    num_checks.append((f'PTH {label} 均值差', f"{v['mean_diff']:+.2f}", f"{v['mean_diff']:+.2f}" in full_text))
    # CI 上下界按绝对值匹配（正负号在文中可能省略）
    lo_s, hi_s = f"{abs(v['ci_lo']):.2f}", f"{abs(v['ci_hi']):.2f}"
    num_checks.append((f'PTH {label} CI', f'{lo_s}～{hi_s}',
                       (lo_s in full_text and hi_s in full_text)))
num_checks.append(('纳入 664 例', '664', '664例' in full_text))
num_checks.append(('PS 可分析 659', '659', '659例' in full_text))
num_checks.append(('匹配 472 对', '472', '472对' in full_text))
num_checks.append(('对照独立个体 112', '112', '112例' in full_text))
num_checks.append(('平均复用 4.21', '4.21', '4.21次' in full_text))
num_checks.append(('最大复用 48', '48', '48次' in full_text))
num_checks.append(('E值 1.59', '1.59', '1.59' in full_text))
num_checks.append(('低PTH POD1 17.6%', '17.6', '17.6%' in full_text))
num_checks.append(('低PTH 6M P=0.250', '0.250', '0.250' in full_text))
num_checks.append(('6M极端值 43.9', '43.9', '43.9' in full_text))
num_checks.append(('剔除极端值后 P=0.007', '0.007', '0.007' in full_text))
num_checks.append(('2M良好恢复 McNemar 0.061', '0.061', '0.061' in full_text))
num_checks.append(('SMD最大 0.193', '0.193', '0.193' in full_text))
num_checks.append(('SMD最大 0.586', '0.586', '0.586' in full_text))
num_checks.append(('失访率 36.6%', '36.6', '36.6%' in full_text))
for name, expect, ok in num_checks:
    print(f'  {"✓" if ok else "✗"} {name} ({expect})')

# 字体
print()
print('=' * 74)
print('8. 字体设置')
print('=' * 74)
from docx.oxml.ns import qn
ea = {}
for p in doc.paragraphs:
    for r in p.runs:
        rPr = r._element.find(qn('w:rPr'))
        if rPr is not None:
            rf = rPr.find(qn('w:rFonts'))
            if rf is not None:
                f = rf.get(qn('w:eastAsia'))
                if f:
                    ea[f] = ea.get(f, 0) + 1
print(f'  东亚字体使用统计: {ea}')
print(f'  {"✓" if ea.get("黑体", 0) > 0 and ea.get("宋体", 0) > 0 else "✗"} 中文字体已正确应用')

print()
print('=' * 74)
n_fail = sum(1 for v in checks.values() if not v) + sum(1 for _, _, ok in num_checks if not ok)
print(f'校验完成：SCI 内容项 {sum(checks.values())}/{len(checks)} 通过；'
      f'数值项 {sum(1 for _,_,ok in num_checks if ok)}/{len(num_checks)} 通过')
print('=' * 74)
