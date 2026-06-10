#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""扫描 app.py 中所有 GBK 不兼容字符并替换"""
import sys

filepath = r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend\app.py'

with open(filepath, encoding='utf-8') as f:
    content = f.read()

# 替换规则：{原字符: 替换字符}
REPLACEMENTS = {
    '\u26A0': '[!]',   # ⚠ WARNING SIGN
    '\u2139': '[i]',   # ℹ INFORMATION SOURCE
    '\u2192': '->',    # → RIGHTWARDS ARROW
    '\u2190': '<-',    # ← LEFTWARDS ARROW
    '\u2705': '[OK]',  # ✅ WHITE HEAVY CHECK MARK
    '\u274C': '[X]',   # ❌ CROSS MARK
    '\u2714': '[v]',   # ✔ HEAVY CHECK MARK
    '\u2718': '[x]',   # ✘ HEAVY BALLOT X
}

changes = []
for ch, replacement in REPLACEMENTS.items():
    if ch in content:
        count = content.count(ch)
        content = content.replace(ch, replacement)
        changes.append(f'  U+{ord(ch):04X} {repr(ch)} -> {repr(replacement)} ({count} 处)')

# 扫描残留的不可GBK编码字符（排除常见中文范围）
problems = []
for i, ch in enumerate(content):
    try:
        ch.encode('gbk')
    except (UnicodeEncodeError, LookupError):
        problems.append(f'  pos {i}: U+{ord(ch):04X} {repr(ch)} ctx={repr(content[max(0,i-10):i+10])}')

if changes:
    with open(filepath, 'w', encoding='utf-8') as f:
        f.write(content)
    print(f'已修复 {len(changes)} 类字符:')
    for c in changes:
        print(c)
else:
    print('无需修复，无问题字符')

if problems:
    print(f'\n仍有 {len(problems)} 处 GBK 不兼容字符:')
    for p in problems[:20]:
        print(p)
else:
    print('\n[OK] 所有字符均可 GBK 编码')
