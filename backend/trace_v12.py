#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""直接在源码层面模拟测试，捕获完整 traceback"""
import sys, os, traceback

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

sys.path.insert(0, r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend')

from app import format_document
import uuid

task_id = str(uuid.uuid4()).replace('-', '')[:16]
in_path  = r'C:\Users\姜少波\Downloads\自动排版\测试文档.docx'
out_path = rf'C:\Users\姜少波\AppData\Local\Temp\gw-formatter\results\{task_id}_output_test.docx'

os.makedirs(os.path.dirname(out_path), exist_ok=True)

try:
    format_document(in_path, out_path)
    print(f'[OK] 排版成功')
except Exception as e:
    print(f'[ERR] 异常类型: {type(e).__name__}')
    print(f'[ERR] 异常信息: {e!r}')
    print('=== 完整 traceback ===')
    traceback.print_exc()
