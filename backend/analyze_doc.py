#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""分析测试文档，找出导致 GBK 编码错误的特殊字符"""
import sys
from docx import Document

doc_path = r'C:\Users\姜少波\Downloads\自动排版\测试文档.docx'
doc = Document(doc_path)

print("=== 文档段落分析 ===")
print(f"共 {len(doc.paragraphs)} 个段落\n")

problem_chars = []
for i, para in enumerate(doc.paragraphs):
    text = para.text
    if not text.strip():
        continue
    
    # 找出无法用GBK编码的字符
    for j, ch in enumerate(text):
        try:
            ch.encode('gbk')
        except (UnicodeEncodeError, LookupError):
            problem_chars.append({
                'para_idx': i,
                'char_pos': j,
                'char': ch,
                'codepoint': f'U+{ord(ch):04X}',
                'context': text[max(0,j-5):j+6]
            })
    
    print(f"[段落 {i:02d}] {text[:80]}")

print("\n=== 无法GBK编码的字符 ===")
if problem_chars:
    for item in problem_chars:
        print(f"  段落{item['para_idx']} 位置{item['char_pos']}: {item['codepoint']} {repr(item['char'])}")
        print(f"    上下文: {repr(item['context'])}")
        print(f"    字符名: ", end="")
        try:
            import unicodedata
            print(unicodedata.name(item['char'], '未知'))
        except:
            print("未知")
else:
    print("  未发现问题字符")

# 检查所有 runs 中的字符
print("\n=== Run 级别检查 ===")
run_problems = []
for i, para in enumerate(doc.paragraphs):
    for k, run in enumerate(para.runs):
        text = run.text
        for j, ch in enumerate(text):
            try:
                ch.encode('gbk')
            except (UnicodeEncodeError, LookupError):
                run_problems.append({
                    'para': i, 'run': k, 'pos': j,
                    'char': ch, 'code': f'U+{ord(ch):04X}',
                    'ctx': text[max(0,j-5):j+6]
                })

if run_problems:
    print(f"发现 {len(run_problems)} 处 run 级别的问题字符:")
    for r in run_problems:
        print(f"  段落{r['para']} Run{r['run']} 位置{r['pos']}: {r['code']} {repr(r['char'])} 上下文:{repr(r['ctx'])}")
else:
    print("  Run级别无问题字符")
