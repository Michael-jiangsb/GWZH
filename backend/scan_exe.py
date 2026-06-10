#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""解包 EXE 中的 PYZ，搜索 app 模块的 bytecode 中是否含有 ⚠"""
import sys, struct, marshal, dis, os

exe_path = r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend\dist\gw-formatter-v12\gw-formatter-v12.exe'

# 读取 EXE
with open(exe_path, 'rb') as f:
    data = f.read()

# 在 EXE 中搜索 ⚠ 的 UTF-8 编码: E2 9A A0
pattern = '\u26a0'.encode('utf-8')  # b'\xe2\x9a\xa0'
print(f'搜索 UTF-8 bytes: {pattern.hex()}')

positions = []
start = 0
while True:
    pos = data.find(pattern, start)
    if pos == -1:
        break
    positions.append(pos)
    start = pos + 1

print(f'在 EXE 中找到 {len(positions)} 处 ⚠ (UTF-8)')
for p in positions[:10]:
    ctx = data[max(0,p-20):p+30]
    print(f'  offset {p}: {ctx!r}')
