#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""启动 v12 EXE 并进行冒烟测试"""
import subprocess, time, urllib.request, urllib.error, json, os, signal, sys

EXE = r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend\dist\gw-formatter-v12\gw-formatter-v12.exe'
TEST_DOC = r'C:\Users\姜少波\Downloads\自动排版\测试文档.docx'

print("启动 gw-formatter-v12.exe ...")
proc = subprocess.Popen([EXE], stdout=subprocess.PIPE, stderr=subprocess.PIPE)
time.sleep(5)

def get(url):
    try:
        with urllib.request.urlopen(url, timeout=5) as r:
            return r.status, r.read().decode('utf-8')
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode('utf-8')
    except Exception as e:
        return 0, str(e)

# 测试首页
code, body = get('http://localhost:5000/')
print(f'[首页] {code} ({len(body)} 字节) {"OK" if code==200 else "FAIL"}')

# 测试 defaults
code, body = get('http://localhost:5000/api/defaults')
if code == 200:
    d = json.loads(body)
    print(f'[defaults] OK - keys: {list(d["data"].keys())[:5]}')
else:
    print(f'[defaults] FAIL {code}')

# 测试排版（multipart 上传）
import urllib.parse, mimetypes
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
        resp = json.loads(r.read().decode('utf-8'))
        if resp.get('success'):
            print(f'[排版] OK - task_id={resp["task_id"]}')
        else:
            print(f'[排版] FAIL - {resp}')
except Exception as e:
    print(f'[排版] ERROR: {e}')

# 关闭进程
proc.terminate()
print("\n所有测试完成，EXE 已终止。")
