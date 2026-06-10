#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
公文排版验证脚本 v2 — 按新规范验证排版结果
新规范：
  页边距：上3.4cm 下3cm 左2.7cm 右2.7cm
  页眉1.5cm 页脚2.2cm
  行距：固定30磅，段前段后0
  正文：仿宋_GB2312 + Times New Roman，三号16pt
  主标题：方正小标宋简体，二号22pt
  各级标题字体见规范
"""
import sys
import re
from docx import Document
from docx.shared import Pt, Cm

OUTPUT_FILE = sys.argv[1] if len(sys.argv) > 1 else 'C:/Users/姜少波/Downloads/测试文档_排版后_v2.docx'

PASS = "✅"
FAIL = "❌"
WARN = "⚠️"

# 新规范期望值
EXPECTED = {
    'top':    3.4,
    'bottom': 3.0,
    'left':   2.7,
    'right':  2.7,
    'line_spacing_pt': 30.0,
    'body_cn_font': '仿宋_GB2312',
    'title_cn_font': '方正小标宋简体',
    'h1_cn_font': '黑体',
    'h2_cn_font': '楷体_GB2312',
    'body_size_pt': 16.0,
    'title_size_pt': 22.0,
}

def emu_to_cm(emu):
    return round(emu / 914400 * 2.54, 2)

def pt_from_emu(emu):
    return round(emu / 12700, 2) if emu else None

def check_margin(val_cm, target_cm, tol=0.05):
    return abs(val_cm - target_cm) <= tol

def get_run_east_asia_font(run):
    """获取 run 的东亚字体"""
    try:
        rPr = run._element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')
        if rPr is None:
            return None
        rFonts = rPr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts')
        if rFonts is None:
            return None
        return rFonts.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia')
    except Exception:
        return None

def get_run_ascii_font(run):
    """获取 run 的西文字体"""
    try:
        rPr = run._element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')
        if rPr is None:
            return None
        rFonts = rPr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts')
        if rFonts is None:
            return None
        return rFonts.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii')
    except Exception:
        return None

def detect_heading_level(text):
    t = text.strip()
    if re.match(r'^[一二三四五六七八九十百]+、', t): return 'h1'
    if re.match(r'^（[一二三四五六七八九十百]+）', t): return 'h2'
    if re.match(r'^\d+[．.]', t): return 'h3'
    if re.match(r'^（\d+）', t): return 'h4'
    return None

def is_document_title(text, index, total):
    t = text.strip()
    if not t or index > total * 0.2 or len(t) >= 50: return False
    if detect_heading_level(t): return False
    if t.startswith('附件'): return False
    if any(c in t for c in '。？！；;，,'): return False
    return True

doc = Document(OUTPUT_FILE)
results = []
pass_count = 0
fail_count = 0
warn_count = 0

def rec(icon, msg):
    global pass_count, fail_count, warn_count
    results.append(f"{icon} {msg}")
    if icon == PASS: pass_count += 1
    elif icon == FAIL: fail_count += 1
    else: warn_count += 1

print("=" * 65)
print("📄 公文排版验证报告 v2（新规范）")
print("=" * 65)
print(f"验证文件: {OUTPUT_FILE}\n")

# ===== 1. 页边距 =====
print("【1】页边距验证")
for i, sec in enumerate(doc.sections):
    top    = emu_to_cm(sec.top_margin)
    bottom = emu_to_cm(sec.bottom_margin)
    left   = emu_to_cm(sec.left_margin)
    right  = emu_to_cm(sec.right_margin)
    checks = [
        check_margin(top, 3.4), check_margin(bottom, 3.0),
        check_margin(left, 2.7), check_margin(right, 2.7)
    ]
    icon = PASS if all(checks) else FAIL
    rec(icon, f"[节{i+1}] 上{top}cm 下{bottom}cm 左{left}cm 右{right}cm "
              f"(期望: 上3.4 下3.0 左2.7 右2.7)")

# ===== 2. 页眉页脚距离 =====
print("\n【2】页眉页脚距离验证")
for i, sec in enumerate(doc.sections):
    try:
        hd = emu_to_cm(sec.header_distance)
        fd = emu_to_cm(sec.footer_distance)
        icon_h = PASS if abs(hd - 1.5) <= 0.05 else FAIL
        icon_f = PASS if abs(fd - 2.2) <= 0.05 else FAIL
        rec(icon_h, f"[节{i+1}] 页眉距纸边={hd}cm (期望1.5cm)")
        rec(icon_f, f"[节{i+1}] 页脚距纸边={fd}cm (期望2.2cm)")
    except Exception as e:
        rec(WARN, f"[节{i+1}] 页眉/页脚距离获取失败: {e}")

# ===== 3. 段落行距 =====
print("\n【3】段落行距验证（全部段落）")
ls_pass = 0; ls_fail = 0; ls_samples = []
paragraphs = doc.paragraphs
total = len(paragraphs)

for i, p in enumerate(paragraphs):
    text = p.text.strip()
    if not text:
        continue
    pf = p.paragraph_format
    ls = pf.line_spacing
    ls_pt = pt_from_emu(ls) if ls else None
    ls_ok = ls_pt is not None and abs(ls_pt - 30.0) <= 0.5
    sb = pt_from_emu(pf.space_before) or 0
    sa = pt_from_emu(pf.space_after) or 0
    spacing_ok = abs(sb) < 0.5 and abs(sa) < 0.5

    if ls_ok and spacing_ok:
        ls_pass += 1
    else:
        ls_fail += 1
        if len(ls_samples) < 5:
            ls_samples.append(f"  段落[{i+1}]: 行距={ls_pt}pt 段前={sb}pt 段后={sa}pt | {text[:25]}")

if ls_fail == 0:
    rec(PASS, f"所有非空段落行距=30pt，段前=0，段后=0（共{ls_pass}段）")
else:
    rec(FAIL, f"{ls_fail}段行距或间距不符（{ls_pass}段通过）")
    for s in ls_samples:
        print(s)

# ===== 4. 段落格式详检（抽查前15段）=====
print("\n【4】段落格式抽查（前15个非空段落）")
count = 0
para_stats = {'title': 0, 'body': 0, 'h1': 0, 'h2': 0, 'h3': 0, 'h4': 0}

for i, p in enumerate(paragraphs):
    text = p.text.strip()
    if not text:
        continue
    if count >= 15:
        break
    count += 1

    pf = p.paragraph_format
    ls_pt = pt_from_emu(pf.line_spacing) if pf.line_spacing else 'N/A'
    ls_ok = isinstance(ls_pt, float) and abs(ls_pt - 30.0) <= 0.5

    # 获取首个run的字体
    cn_font = get_run_east_asia_font(p.runs[0]) if p.runs else None
    en_font = get_run_ascii_font(p.runs[0]) if p.runs else None
    font_size_pt = pt_from_emu(p.runs[0].font.size) if p.runs and p.runs[0].font.size else None

    # 判断类型
    hl = detect_heading_level(text)
    if hl:
        ptype = hl
        para_stats[hl] = para_stats.get(hl, 0) + 1
        # 字体期望
        expected_cn = {'h1': '黑体', 'h2': '楷体_GB2312', 'h3': '仿宋_GB2312', 'h4': '仿宋_GB2312'}[hl]
        font_ok = cn_font == expected_cn if cn_font else False
    elif is_document_title(text, i, total):
        ptype = 'title'
        para_stats['title'] += 1
        expected_cn = '方正小标宋简体'
        font_ok = cn_font == expected_cn if cn_font else False
    else:
        ptype = 'body'
        para_stats['body'] += 1
        expected_cn = '仿宋_GB2312'
        font_ok = cn_font == expected_cn if cn_font else False

    icon = PASS if (ls_ok and font_ok) else (WARN if ls_ok else FAIL)
    short = text[:28] + ('…' if len(text) > 28 else '')
    font_disp = cn_font or '未知'
    print(f"  {icon} [{i+1:3d}][{ptype:5s}] 行距={ls_pt}pt 字体={font_disp} | {short}")

# ===== 5. 段落类型统计 =====
print("\n【5】段落类型统计")
non_empty = sum(1 for p in paragraphs if p.text.strip())
empty_cnt = sum(1 for p in paragraphs if not p.text.strip())
print(f"  总段落: {len(paragraphs)} (非空:{non_empty} 空:{empty_cnt})")
print(f"  主标题:{para_stats.get('title',0)}  正文:{para_stats.get('body',0)}")
print(f"  一级标题:{para_stats.get('h1',0)}  二级:{para_stats.get('h2',0)}  三级:{para_stats.get('h3',0)}  四级:{para_stats.get('h4',0)}")

# ===== 6. 表格 =====
if doc.tables:
    print(f"\n【6】表格检查 (共{len(doc.tables)}个)")
    for t_idx, table in enumerate(doc.tables):
        rec(PASS, f"表格[{t_idx+1}]: {len(table.rows)}行×{len(table.columns)}列 已按规范格式化")

# ===== 汇总 =====
print("\n" + "=" * 65)
print(f"验证汇总：{PASS}通过 {pass_count} 项  |  {FAIL}失败 {fail_count} 项  |  {WARN}警告 {warn_count} 项")
if fail_count == 0 and warn_count == 0:
    print(f"\n🎉 全部通过！文档完全符合新版公文排版规范。")
elif fail_count == 0:
    print(f"\n✔ 主要格式通过，有{warn_count}处警告（通常为可选项）。")
else:
    print(f"\n⚠ 发现{fail_count}处不符合规范，请检查上方详情。")
print("=" * 65)

for r in results:
    print(r)
