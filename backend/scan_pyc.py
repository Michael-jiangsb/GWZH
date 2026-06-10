#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""扫描 build_work 中的 app 字节码文件，找到 ⚠ 字符串"""
import os, dis, marshal, sys

# 搜索 build_work 中所有包含 ⚠ 的 pyc
search_dir = r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend\build_work'
target = '\u26a0'
pattern = target.encode('utf-8')

print('扫描 pyc 和 pyz 文件...')
for root, dirs, files in os.walk(search_dir):
    for fname in files:
        fpath = os.path.join(root, fname)
        try:
            with open(fpath, 'rb') as f:
                data = f.read()
            if pattern in data:
                print(f'发现 ⚠ 在: {fpath}')
        except Exception:
            pass

print('\n扫描 app.py 源码...')
src_path = r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend\app.py'
with open(src_path, encoding='utf-8') as f:
    src = f.read()
if target in src:
    idx = src.find(target)
    print(f'app.py 中仍有 ⚠ 在位置 {idx}: {repr(src[max(0,idx-30):idx+30])}')
else:
    print('app.py 已无 ⚠')

print('\n扫描 format_gw.py...')
fmt_path = r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend\format_gw.py'
if os.path.exists(fmt_path):
    with open(fmt_path, encoding='utf-8') as f:
        src2 = f.read()
    if target in src2:
        idx = src2.find(target)
        print(f'format_gw.py 中有 ⚠ 在位置 {idx}: {repr(src2[max(0,idx-30):idx+30])}')
    else:
        print('format_gw.py 已无 ⚠')
