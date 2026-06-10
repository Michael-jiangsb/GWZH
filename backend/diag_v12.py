#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""诊断排版 500 错误"""
import subprocess, time, urllib.request, urllib.error, json, os

EXE = r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend\dist\gw-formatter-v12\gw-formatter-v12.exe'
TEST_DOC = r'C:\Users\姜少波\Downloads\自动排版\测试文档.docx'

print("启动 EXE ...")
proc = subprocess.Popen([EXE], stdout=subprocess.PIPE, stderr=subprocess.PIPE)
time.sleep(5)

boundary = b'----FormBoundary7MA4YWxkTrZu0gW'
with open(TEST_DOC, 'rb') as f:
    file_data = f.read()

body_bytes = (
    b'--' + boundary + b'\r\n'
    b'Content-Disposition: form-data; name="document"; filename="testdoc.docx"\r\n'
    b'Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n'
    b'\r\n' + file_data + b'\r\n'
    b'--' + boundary + b'--\r\n'
)
req = urllib.request.Request(
    'http://localhost:5000/api/format',
    data=body_bytes,
    headers={'Content-Type': f'multipart/form-data; boundary={boundary.decode()}'}
)
try:
    with urllib.request.urlopen(req, timeout=30) as r:
        print(f'状态码: {r.status}')
        print(r.read().decode('utf-8'))
except urllib.error.HTTPError as e:
    print(f'HTTP {e.code}')
    body = e.read().decode('utf-8', errors='replace')
    print(body)
except Exception as e:
    print(f'ERROR: {e}')

proc.terminate()
