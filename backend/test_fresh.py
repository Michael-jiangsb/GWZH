#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""杀掉所有 gw-formatter 进程，然后用全新 EXE 做测试"""
import subprocess, time, urllib.request, urllib.error, json, os

# 杀掉旧进程
subprocess.run(['taskkill', '/F', '/IM', 'gw-formatter-v12.exe'], capture_output=True)
subprocess.run(['taskkill', '/F', '/IM', 'gw-formatter-v11.exe'], capture_output=True)
time.sleep(2)
print("[*] 已清理旧进程")

EXE = r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend\dist\gw-formatter-v12\gw-formatter-v12.exe'
TEST_DOC = r'C:\Users\姜少波\Downloads\自动排版\测试文档.docx'

env = os.environ.copy()
env['PYTHONUTF8'] = '1'
env['PYTHONIOENCODING'] = 'utf-8:replace'

print(f"启动: {EXE}")
proc = subprocess.Popen([EXE], env=env,
                        stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                        encoding='utf-8', errors='replace')
time.sleep(6)

# 测试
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
        resp_body = r.read().decode('utf-8')
        d = json.loads(resp_body)
        if d.get('success'):
            print(f'[OK] 排版成功! task_id={d["task_id"]}')
        else:
            print(f'[FAIL] {resp_body[:500]}')
except urllib.error.HTTPError as e:
    body = e.read().decode('utf-8', errors='replace')
    d = json.loads(body) if body.startswith('{') else {}
    print(f'HTTP {e.code}: {d.get("error","")[:200]}')
    if d.get('traceback'):
        print('--- traceback ---')
        print(d['traceback'][:2000])
except Exception as e:
    print(f'ERROR: {e}')

# 读取 EXE 输出
proc.terminate()
try:
    out, err = proc.communicate(timeout=5)
    print(f'\n=== EXE stdout (last 2000 chars) ===\n{out[-2000:]}')
    if err:
        print(f'\n=== EXE stderr ===\n{err[-500:]}')
except Exception:
    pass
