# -*- coding: utf-8 -*-
"""参考文献重编号：按正文首次出现顺序重排 refs，并同步修改正文引用标记。

安全策略：
- 仅对「行首为单引号的纯字符串字面量行」做引用替换，
  彻底避开 doc.sections[0] / table.rows[0].cells[i] 等代码下标
- refs 列表块整体排除（另行重建）
- 一次映射、一次替换，避免链式冲突
- 输出映射表供人工复核
"""
import ast
import re

PATH = 'analysis/10_create_docx_windows.py'
src = open(PATH, encoding='utf-8').read()
lines = src.split('\n')

# ---- 定位 refs 列表块 ----
refs_start = refs_end = None
for i, l in enumerate(lines):
    if l.strip().startswith('refs = ['):
        refs_start = i
    if refs_start is not None and l.strip() == ']':
        refs_end = i
        break
assert refs_start is not None and refs_end is not None, '未定位 refs 列表'
print('refs 列表: 行 %d - %d' % (refs_start + 1, refs_end + 1))

# ---- 提取 refs 条目 ----
ref_entries = []
for l in lines[refs_start + 1:refs_end]:
    m = re.match(r"\s*'\[(\d+)\](.*)',\s*$", l)
    if m:
        ref_entries.append((int(m.group(1)), m.group(2)))
assert len(ref_entries) == 35, 'refs 条目数异常: %d' % len(ref_entries)
old_to_text = dict(ref_entries)

CITE = re.compile(r'\[(\d+(?:\s*[,，]\s*\d+)*)\]')


def is_string_literal_line(line):
    """判断该行是否为纯字符串字面量行（行首空白后以 ' 开头）。"""
    s = line.lstrip()
    return s.startswith("'") or s.startswith('"')


def extract_literal(line):
    """从行中提取字符串字面量的 (prefix, literal_text, suffix)。"""
    s = line.lstrip()
    lead = line[:len(line) - len(s)]
    quote = s[0]
    # 找最后一个未转义的引号
    end = -1
    for k in range(len(s) - 1, 0, -1):
        if s[k] == quote and s[k - 1] != '\\':
            end = k
            break
    if end < 0:
        return None
    return lead, s[1:end], s[end:]


# ---- 第一遍：收集首次出现顺序（仅字符串字面量） ----
first = {}
for i, l in enumerate(lines):
    if refs_start <= i <= refs_end:
        continue
    if not is_string_literal_line(l):
        continue
    got = extract_literal(l)
    if not got:
        continue
    for m in CITE.finditer(got[1]):
        for n in re.findall(r'\d+', m.group(1)):
            n = int(n)
            if n not in first:
                first[n] = (i + 1, m.group(0))

order = sorted(first.keys(), key=lambda n: first[n][0])
missing = [i for i in range(1, 36) if i not in first]
assert not missing, '未被引用的文献: %s' % missing
assert order != list(range(1, 36)) or True
print('首次出现顺序（按行号）覆盖全部 35 条 ✓')
for n in order:
    print('   首次出现: [%2d] @ L%d' % (n, first[n][0]))

old_to_new = {old: i + 1 for i, old in enumerate(order)}


def repl(m):
    nums = [int(x) for x in re.findall(r'\d+', m.group(1))]
    new = sorted(old_to_new[n] for n in nums)
    return '[' + ','.join(str(x) for x in new) + ']'


# ---- 第二遍：替换 ----
new_lines = list(lines)
changed = 0
for i, l in enumerate(lines):
    if refs_start <= i <= refs_end:
        continue
    if not is_string_literal_line(l):
        continue
    got = extract_literal(l)
    if not got:
        continue
    lead, text, suf = got
    new_text = CITE.sub(repl, text)
    if new_text != text:
        changed += 1
        new_lines[i] = lead + ('\'' if l.lstrip().startswith("'") else '"') + \
            new_text + suf

# ---- 重建 refs 列表 ----
new_ref_lines = []
for i, old in enumerate(order, start=1):
    new_ref_lines.append("    '[%d] %s'," % (i, old_to_text[old]))
new_lines[refs_start + 1:refs_end] = new_ref_lines

open(PATH, 'w', encoding='utf-8').write('\n'.join(new_lines))

print('正文引用标记改动行数: %d' % changed)
print('\n重排映射表（旧号 -> 新号）:')
for old in range(1, 36):
    print('  [%2d] -> [%2d]  %s' % (old, old_to_new[old],
                                     old_to_text[old][:80]))
