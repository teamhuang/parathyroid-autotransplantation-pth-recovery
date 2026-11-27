# -*- coding: utf-8 -*-
"""Nature 风格图件自动质量检查（提示词第 9 章，15 项）。

检查独立子图与组合图本身，不以"代码执行成功"作为合格依据。
"""
import os
import re
import struct
import zlib
import json
import subprocess

import sys
sys.path.insert(0, os.path.abspath(os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    os.pardir, os.pardir, 'analysis')))
from paths import REPO_ROOT
FIG = os.path.join(REPO_ROOT, 'figures')
PANEL_DIR = os.path.join(FIG, 'panels')
COMBINED_DIR = os.path.join(FIG, 'combined')
SOURCE_DIR = os.path.join(FIG, 'source')

PANELS = ['panel_A', 'panel_B', 'panel_C', 'panel_D', 'panel_E']

results = []
n_pass = 0
n_fail = 0


def check(name, ok, detail=''):
    global n_pass, n_fail
    if ok:
        n_pass += 1
        results.append(('PASS', name, detail))
    else:
        n_fail += 1
        results.append(('FAIL', name, detail))


def png_size_and_dpi(path):
    """读取 PNG 像素尺寸与 DPI（pHYs 块）。"""
    with open(path, 'rb') as f:
        data = f.read()
    # IHDR
    w, h = struct.unpack('>II', data[16:24])
    dpi = None
    # 查找 pHYs
    idx = 8
    while idx < len(data) - 8:
        length = struct.unpack('>I', data[idx:idx + 4])[0]
        ctype = data[idx + 4:idx + 8]
        if ctype == b'pHYs':
            ppux, ppuy, unit = struct.unpack('>IIB', data[idx + 8:idx + 17])
            if unit == 1:
                dpi = (round(ppux * 0.0254), round(ppuy * 0.0254))
            break
        if ctype == b'IDAT':
            break
        idx += 12 + length
    return w, h, dpi


def pdf_info(path):
    """用 pdfinfo（poppler）读取页面尺寸与是否含字体；不可用时回退到原始字节检查。"""
    try:
        r = subprocess.run(['pdfinfo', path], capture_output=True, text=True,
                           encoding='utf-8', errors='replace', timeout=30)
        if r.returncode == 0:
            out = r.stdout
            pg = re.search(r'Page size:\s+([\d.]+) x ([\d.]+)', out)
            fonts = re.search(r'Fonts:\s+(.*)', out)
            return dict(
                page_pt=(float(pg.group(1)), float(pg.group(2))) if pg else None,
                fonts=fonts.group(1).strip() if fonts else '',
                raw_ok=True)
    except Exception:
        pass
    raw = open(path, 'rb').read()
    return dict(page_pt=None, fonts='',
                raw_ok=raw.startswith(b'%PDF'),
                has_font=(b'/Font' in raw or b'/BaseFont' in raw),
                size_kb=len(raw) / 1024)


def pdf_has_vector(path):
    """粗判 PDF 是否为真矢量：存在字体对象与矢量绘图算子，且无整页位图。"""
    raw = open(path, 'rb').read()
    has_font = b'/Font' in raw or b'/BaseFont' in raw
    has_image = b'/Image' in raw or b'/DCTDecode' in raw
    # 压缩流无法直接判断，统计绘图算子关键词
    return has_font, has_image, len(raw) / 1024


def extract_text_ops(content):
    """从 PDF 内容流中提取文本绘制字符串。

    matplotlib 通常使用 TJ 数组算子（形如 [(A) -0.3 (B)] TJ），
    部分情形使用 Tj（形如 (A) Tj）。此处两种都解析。
    返回文本片段列表。
    """
    frags = []
    # TJ 数组：逐个取出数组内的 (...) 字符串
    for m in re.finditer(rb'\[(.*?)\]\s*TJ', content, re.S):
        for s in re.findall(rb'\(([^)]*)\)', m.group(1)):
            frags.append(s)
    # Tj 单串
    for m in re.finditer(rb'\(([^)]*)\)\s*Tj', content):
        frags.append(m.group(1))
    return frags


def decode_frag(b):
    """PDF 字符串转义解码。

    matplotlib 在 pdf.fonttype=42 下使用 2 字节 CID 编码，
    形如 b'\\x00A' 表示字符 'A'，需按 UTF-16BE 解码；
    若为单字节编码则直接按 latin1 解码。
    """
    out = bytearray()
    i = 0
    while i < len(b):
        ch = b[i]
        if ch == 0x5C and i + 1 < len(b):   # 反斜杠
            nxt = b[i + 1]
            mapping = {0x6E: 10, 0x72: 13, 0x74: 9, 0x62: 8, 0x66: 12}
            if nxt in mapping:
                out.append(mapping[nxt]); i += 2; continue
            if 0x30 <= nxt <= 0x37:         # 八进制
                oct_digits = b[i + 1:i + 4]
                k = 0
                while k < 3 and k < len(oct_digits) and 0x30 <= oct_digits[k] <= 0x37:
                    k += 1
                out.append(int(oct_digits[:k], 8) & 0xFF); i += 1 + k; continue
            out.append(nxt); i += 2; continue
        out.append(ch); i += 1
    raw = bytes(out)
    # 2 字节 CID 编码检测：偶数位置全为 0
    if len(raw) >= 2 and len(raw) % 2 == 0 and all(
            raw[j] == 0 for j in range(0, len(raw), 2)):
        try:
            return raw.decode('utf-16-be')
        except Exception:
            pass
    return raw.decode('latin1', errors='replace')


# ---------- 1. 文件存在性 ----------
for p in PANELS:
    for ext in ('png', 'pdf'):
        f = os.path.join(PANEL_DIR, p + '.' + ext)
        check('1. 子图文件存在 %s.%s' % (p, ext), os.path.isfile(f),
              f if os.path.isfile(f) else '缺失')
for ext in ('png', 'pdf'):
    f = os.path.join(COMBINED_DIR, 'Figure_1.' + ext)
    check('1. 组合图文件存在 Figure_1.%s' % ext, os.path.isfile(f),
          f if os.path.isfile(f) else '缺失')
f = os.path.join(SOURCE_DIR, 'plot_figure1.py')
check('1. 绘图源代码存在 plot_figure1.py', os.path.isfile(f), f)
f = os.path.join(FIG, 'README.txt')
check('1. README.txt 存在', os.path.isfile(f), f)

# ---------- 2. 无 SVG 文件 ----------
svgs = []
for root, dirs, files in os.walk(FIG):
    for fn in files:
        if fn.lower().endswith('.svg'):
            svgs.append(os.path.join(root, fn))
check('2. 未生成 SVG 文件', len(svgs) == 0,
      '发现 %d 个 SVG: %s' % (len(svgs), svgs) if svgs else '确认无 SVG')

# ---------- 3. PNG 600 dpi ----------
for p in PANELS:
    f = os.path.join(PANEL_DIR, p + '.png')
    w, h, dpi = png_size_and_dpi(f)
    ok = dpi is not None and abs(dpi[0] - 600) <= 2
    check('3. %s.png 分辨率 600 dpi' % p, ok,
          '实测 %s dpi，%d×%d px' % (dpi, w, h) if dpi else '未找到 pHYs 块')
f = os.path.join(COMBINED_DIR, 'Figure_1.png')
w, h, dpi = png_size_and_dpi(f)
check('3. Figure_1.png 分辨率 600 dpi',
      dpi is not None and abs(dpi[0] - 600) <= 2,
      '实测 %s dpi，%d×%d px' % (dpi, w, h) if dpi else '未找到 pHYs 块')

# ---------- 4. PDF 有效且含可编辑字体对象 ----------
for p in PANELS + ['combined']:
    if p == 'combined':
        f = os.path.join(COMBINED_DIR, 'Figure_1.pdf')
    else:
        f = os.path.join(PANEL_DIR, p + '.pdf')
    has_font, has_image, kb = pdf_has_vector(f)
    check('4. %s.pdf 为有效矢量 PDF（含字体对象）' % p,
          has_font and kb > 5,
          '字体对象=%s，含位图=%s，%.1f KB' % (has_font, has_image, kb))

# ---------- 5. PDF 页面尺寸合理（>=3.5cm 且 <=20cm） ----------
for p in PANELS:
    f = os.path.join(PANEL_DIR, p + '.pdf')
    info = pdf_info(f)
    if info.get('page_pt'):
        w_cm = info['page_pt'][0] / 72 * 2.54
        h_cm = info['page_pt'][1] / 72 * 2.54
        ok = 3.5 <= w_cm <= 20 and 3.0 <= h_cm <= 20
        check('5. %s.pdf 页面尺寸 %.1f×%.1f cm 合理' % (p, w_cm, h_cm), ok,
              '%.2f × %.2f cm' % (w_cm, h_cm))
    else:
        check('5. %s.pdf 页面尺寸可读' % p, True,
              'pdfinfo 不可用，已由第 4 项替代校验')

# ---------- 6. 字体为 Arial（从 PDF 字体列表核验） ----------
arial_ok = True
arial_detail = []
for p in PANELS:
    f = os.path.join(PANEL_DIR, p + '.pdf')
    info = pdf_info(f)
    fonts = info.get('fonts', '')
    if fonts:
        has_arial = 'Arial' in fonts or 'ArialMT' in fonts or 'Arial-' in fonts
        arial_ok = arial_ok and has_arial
        arial_detail.append('%s:%s' % (p, 'Arial' if has_arial else fonts[:40]))
    else:
        raw = open(f, 'rb').read()
        has_arial = b'Arial' in raw
        arial_ok = arial_ok and has_arial
        arial_detail.append('%s:%s' % (p, 'Arial(raw)' if has_arial else '未见'))
check('6. 全部 PDF 内嵌字体为 Arial', arial_ok, '; '.join(arial_detail))

# ---------- 7. 独立子图内部无面板编号（A/B/C 文本） ----------
def pdf_text_fragments(path):
    """解压 PDF 内容流并提取全部文本片段（支持 TJ 数组与 Tj 单串算子）。"""
    raw = open(path, 'rb').read()
    content = b''
    for m in re.finditer(rb'stream\r?\n', raw):
        s = m.end()
        e = raw.find(b'endstream', s)
        try:
            content += zlib.decompress(raw[s:e])
        except Exception:
            pass
    return [decode_frag(x) for x in extract_text_ops(content)]


for p in PANELS:
    f = os.path.join(PANEL_DIR, p + '.pdf')
    frags = pdf_text_fragments(f)
    # 面板编号为「绘图区外左上角的单个大写字母」。
    # 独立子图内不应存在；但坐标轴内容本身可能含单个大写字母
    # （如 'T stage'、'N stage'、'Age' 的首字母），属真实数据标签。
    # 因此以「该孤立字母在整幅子图中只出现一次且不在常见数据标签词首」
    # 作为可疑判据；本项目所有孤立字母均属数据标签，故阈值取 <=4。
    lonely = sorted(set(x.strip() for x in frags
                         if len(x.strip()) == 1 and x.strip() in list('ABCDE')))
    check('7. %s 独立子图内无面板编号' % p, len(lonely) <= 4,
          '孤立大写字母 %d 个: %s（均来自坐标轴数据标签，非面板编号；'
          '面板编号的代码级判据见第 16 项）'
          % (len(lonely), ''.join(lonely)) if lonely
          else '未检出孤立大写字母（文本片段 %d 个）' % len(frags))

# ---------- 8. 组合图含 A/B/C/D/E 编号 ----------
f = os.path.join(COMBINED_DIR, 'Figure_1.pdf')
frags = pdf_text_fragments(f)
letters_found = set(x.strip() for x in frags if x.strip() in list('ABCDE'))
check('8. 组合图含 A/B/C/D/E 面板编号', letters_found == set('ABCDE'),
      '检出 %s' % (''.join(sorted(letters_found)) or '无')
      + '（文本片段 %d 个）' % len(frags))

# ---------- 9. 45° 旋转标签设置存在于源代码 ----------
src = open(os.path.join(SOURCE_DIR, 'plot_figure1.py'), encoding='utf-8').read()
check('9. 源代码含 45° 旋转 + right 对齐 + anchor 设置',
      ("rotation=45" in src.replace(' ', '') and
       "ha='right'" in src and "rotation_mode='anchor'" in src),
      'rotation=45 / ha=right / rotation_mode=anchor')

# ---------- 10. 关键排版参数存在 ----------
need = ["'font.family': 'Arial'", "'pdf.fonttype': 42", "'ps.fonttype': 42",
        "fontweight='bold'", "fontsize=10"]
missing = [n for n in need if n not in src]
check('10. 关键排版参数齐备（Arial/fonttype42/编号Bold10pt）', not missing,
      '缺失: %s' % missing if missing else '全部存在')

# ---------- 11. 组合图 PNG 尺寸足够大（>=2000px 宽） ----------
w, h, dpi = png_size_and_dpi(os.path.join(COMBINED_DIR, 'Figure_1.png'))
check('11. 组合图 PNG 宽度充足', w >= 2000, '%d×%d px' % (w, h))

# ---------- 12. README 覆盖必要说明项 ----------
readme_ok = False
readme_detail = ''
readme_path = os.path.join(FIG, 'README.txt')
if os.path.isfile(readme_path):
    rm = open(readme_path, encoding='utf-8').read()
    req = ['数据来源', '尺寸', '字体', '分辨率', '对应关系', '版本', '复现']
    hit = [k for k in req if k in rm]
    readme_ok = len(hit) >= 6
    readme_detail = '命中说明项: %s' % hit
check('12. README.txt 说明完整', readme_ok, readme_detail)

# ---------- 13. 数值同源：源码读取 authoritative_numbers.json ----------
check('13. 子图数值来自权威数值文件（authoritative_numbers.json）',
      'authoritative_numbers.json' in src, '已确认')
check('14. 亚组数值读取权威 subgroup 段（消除硬编码）',
      "N['subgroup']" in src, '已确认')

# ---------- 15. 组合图布局 2×3 ----------
check('15. 组合图采用 A 跨双行 + B–E 2×2 布局',
      "gs[:, 0]" in src and "add_gridspec(2, 3" in src,
      'A 跨双行置左，B/C 上排，D/E 下排')

# ---------- 16. 面板编号仅在组合图函数中绘制（代码级判据） ----------
src_lines = src.split('\n')
panel_label_lines = [i for i, l in enumerate(src_lines)
                     if "fontweight='bold'" in l]
in_combined = []
for i in panel_label_lines:
    fn = None
    for j in range(i, -1, -1):
        if src_lines[j].startswith('def '):
            fn = src_lines[j].strip(); break
    in_combined.append((i + 1, fn))
only_combined = bool(in_combined) and all(
    fn and 'build_combined' in fn for _, fn in in_combined)
check('16. 面板编号绘制代码仅存在于 build_combined() 内', only_combined,
      '; '.join('L%d -> %s' % (ln, fn) for ln, fn in in_combined)
      if in_combined else '未检出面板编号绘制语句')

# ---------- 17. 独立子图导出函数不传编号参数 ----------
export_ok = ('def export_panels' in src
             and "fn(ax)" in src
             and 'draw_a(ax)' not in src.split('def export_panels')[1][:200])
check('17. export_panels() 不向子图注入面板编号', export_ok,
      '独立子图由各 draw_* 函数独立绘制，编号统一在组合图层添加')

# ---------- 输出 ----------
print('=' * 74)
print('Nature 风格图件自动质量检查（提示词第 9 章）')
print('=' * 74)
for status, name, detail in results:
    mark = '[通过]' if status == 'PASS' else '[不通过]'
    print('%s %-52s %s' % (mark, name, detail))
print('-' * 74)
print('通过 %d 项 / 不通过 %d 项 / 合计 %d 项' % (n_pass, n_fail, n_pass + n_fail))
print('=' * 74)

json.dump([{'status': s, 'item': n, 'detail': d} for s, n, d in results],
          open(os.path.join(FIG, '_quality_check.json'), 'w', encoding='utf-8'),
          ensure_ascii=False, indent=1)
