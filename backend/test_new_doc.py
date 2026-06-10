#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""快速验证测试文档排版是否正常"""
import sys, os

# 强制UTF-8输出
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

sys.path.insert(0, r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend')

try:
    from app import format_document
    print("[OK] 模块导入成功")
except Exception as e:
    print(f"[ERR] 导入失败: {e}")
    sys.exit(1)

in_path  = r'C:\Users\姜少波\Downloads\自动排版\测试文档.docx'
out_path = r'C:\Users\姜少波\Downloads\自动排版\测试文档_排版后.docx'

try:
    format_document(in_path, out_path)
    print(f"\n[OK] 排版成功！输出: {out_path}")
except Exception as e:
    print(f"\n[ERR] 排版失败: {e}")
    import traceback
    traceback.print_exc()
