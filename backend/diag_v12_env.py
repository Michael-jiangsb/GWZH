#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""向 EXE 的排版接口发请求，拿到完整 Flask debug traceback"""
import subprocess, time, urllib.request, urllib.error, json, os

EXE = r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend\dist\gw-formatter-v12\gw-formatter-v12.exe'
TEST_DOC = r'C:\Users\姜少波\Downloads\自动排版\测试文档.docx'

# 在环境变量中强制UTF-8
env = os.environ.copy()
env['PYTHONIOENCODING'] = 'utf-8:replace'
env['PYTHONUTF8'] = '1'

print("启动 EXE (PYTHONUTF8=1)...")
proc = subprocess.Popen([EXE], env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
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
        print(f'[OK] {r.status}')
        print(r.read().decode('utf-8'))
except urllib.error.HTTPError as e:
    print(f'HTTP {e.code}')
    body = e.read().decode('utf-8', errors='replace')
    print(body)
except Exception as e:
    print(f'ERROR: {e}')

# 读取EXE的stdout输出
proc.terminate()
out, err = proc.communicate(timeout=5)
print('\n=== EXE stdout ===')
print(out.decode('utf-8', errors='replace'))
print('=== EXE stderr ===')
print(err.decode('utf-8', errors='replace'))
