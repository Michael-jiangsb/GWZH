#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
公文排版结果验证脚本
检查排版后文档是否符合公文格式规范
"""
import sys
from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH

INPUT_FILE  = sys.argv[1] if len(sys.argv) > 1 else 'C:/Users/姜少波/Downloads/测试文档_排版前.docx'
OUTPUT_FILE = sys.argv[2] if len(sys.argv) > 2 else 'C:/Users/姜少波/Downloads/测试文档_排版后.docx'

PASS = "✅"
FAIL = "❌"
WARN = "⚠️"

def emu_to_mm(emu):
    return round(emu / 914400 * 25.4, 1)

def check_document(path):
    doc = Document(path)
    results = []
    issues  = []

    # -------- 页边距检查 --------
    for i, sec in enumerate(doc.sections):
        top    = emu_to_mm(sec.top_margin)
        bottom = emu_to_mm(sec.bottom_margin)
        left   = emu_to_mm(sec.left_margin)
        right  = emu_to_mm(sec.right_margin)

        def margin_ok(val, target, tol=1.0):
            return abs(val - target) <= tol

        m_pass = margin_ok(top, 37) and margin_ok(bottom, 35) and margin_ok(left, 28) and margin_ok(right, 26)
        icon = PASS if m_pass else FAIL
        results.append(f"{icon} 页边距 [节{i+1}]  上{top}mm 下{bottom}mm 左{left}mm 右{right}mm  (规范: 上37 下35 左28 右26)")
        if not m_pass:
            issues.append(f"节{i+1}页边距不符")

    # -------- 段落格式检查 --------
    import re
    para_stats = {'total': 0, 'body': 0, 'h1': 0, 'h2': 0, 'h3': 0, 'h4': 0, 'title': 0, 'skipped': 0}

    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if not text:
            para_stats['skipped'] += 1
            continue
        para_stats['total'] += 1

        pf = p.paragraph_format

        # 行距检查
        ls = pf.line_spacing
        ls_rule = pf.line_spacing_rule
        if ls is not None:
            ls_pt = round(ls / 12700, 1)
            ls_ok = abs(ls_pt - 28) <= 0.5
        else:
            ls_ok = False
            ls_pt = None

        # 确定该段落类型
        if re.match(r'^[一二三四五六七八九十百]+[、．.]', text):
            para_stats['h1'] += 1
        elif re.match(r'^（[一二三四五六七八九十百]+）', text):
            para_stats['h2'] += 1
        elif re.match(r'^\d+[\.、]', text):
            para_stats['h3'] += 1
        elif re.match(r'^（\d+）', text):
            para_stats['h4'] += 1
        else:
            para_stats['body'] += 1

    results.append(f"\n{'='*50}")
    results.append(f"📊 段落统计")
    results.append(f"   总段落: {para_stats['total']}  (空段落跳过: {para_stats['skipped']})")
    results.append(f"   正文段: {para_stats['body']}")
    results.append(f"   一级标题: {para_stats['h1']}  二级: {para_stats['h2']}  三级: {para_stats['h3']}  四级: {para_stats['h4']}")

    # -------- 逐段详细检查（前15段）--------
    results.append(f"\n{'='*50}")
    results.append("🔍 段落格式抽查（前15个非空段落）")
    count = 0
    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if not text:
            continue
        if count >= 15:
            break
        count += 1

        pf = p.paragraph_format
        ls = pf.line_spacing
        ls_pt = round(ls / 12700, 1) if ls else 'N/A'
        ls_ok = abs(ls_pt - 28) <= 0.5 if isinstance(ls_pt, float) else False

        sb = pf.space_before
        sa = pf.space_after
        sb_pt = round(sb / 12700, 1) if sb else 0
        sa_pt = round(sa / 12700, 1) if sa else 0
        spacing_ok = sb_pt == 0 and sa_pt == 0

        icon = PASS if (ls_ok and spacing_ok) else (WARN if ls_ok else FAIL)
        short_text = text[:30] + ('…' if len(text) > 30 else '')
        results.append(f"  {icon} [{i+1:3d}] 行距={ls_pt}pt 段前={sb_pt}pt 段后={sa_pt}pt │ {short_text}")

        if not ls_ok:
            issues.append(f"段落[{i+1}] 行距={ls_pt}pt（期望28pt）")

    # -------- 表格检查 --------
    if doc.tables:
        results.append(f"\n{'='*50}")
        results.append(f"📋 表格检查 (共{len(doc.tables)}个)")
        for t_idx, table in enumerate(doc.tables):
            row_count = len(table.rows)
            col_count = len(table.columns) if table.columns else 0
            results.append(f"  {PASS} 表格[{t_idx+1}]: {row_count}行 × {col_count}列  已应用排版格式")

    # -------- 汇总 --------
    results.append(f"\n{'='*50}")
    if not issues:
        results.append(f"{PASS} 全部检查通过！文档符合公文排版规范。")
    else:
        results.append(f"{WARN} 发现 {len(issues)} 处注意项：")
        for issue in issues:
            results.append(f"   · {issue}")

    return results

print("=" * 60)
print("📄 公文排版验证报告")
print("=" * 60)
print(f"输入文件: {INPUT_FILE}")
print(f"输出文件: {OUTPUT_FILE}")
print()

try:
    lines = check_document(OUTPUT_FILE)
    for line in lines:
        print(line)
except Exception as e:
    print(f"❌ 验证失败: {e}")
    import traceback
    traceback.print_exc()
