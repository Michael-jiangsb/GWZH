"""冒烟测试 v13 EXE：启动 -> 排版测试文档 -> 验证结果 -> 关闭"""
import subprocess, time, urllib.request, urllib.error, json, os, sys

EXE_PATH = r'C:\Users\姜少波\WorkBuddy\2026-05-30-11-59-28\gw-formatter\backend\dist\gw-formatter-v13\gw-formatter-v13.exe'
TEST_DOC = r'C:\Users\姜少波\Downloads\自动排版\测试文档.docx'

# 启动 EXE
print('启动 v13 EXE...')
proc = subprocess.Popen([EXE_PATH], stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                         creationflags=subprocess.CREATE_NO_WINDOW)
time.sleep(5)

def fetch(url):
    try:
        with urllib.request.urlopen(url, timeout=10) as resp:
            return resp.status, resp.read().decode('utf-8', errors='replace')
    except Exception as e:
        return None, str(e)

# 测试首页
code, body = fetch('http://localhost:5000/')
print(f'首页: {code} ({len(body)} bytes)' if code else f'首页失败: {body}')

# 测试 defaults
code, body = fetch('http://localhost:5000/api/defaults')
if code == 200:
    d = json.loads(body)
    print(f'/api/defaults: OK, keys={list(d["data"].keys())[:5]}')
else:
    print(f'/api/defaults 失败: {code} {body[:200]}')

# 上传测试文档
import io
boundary = '----FormBoundary7MA4YWxkTrZu0gW'
with open(TEST_DOC, 'rb') as f:
    file_data = f.read()

body_bytes = (
    f'--{boundary}\r\n'
    f'Content-Disposition: form-data; name="document"; filename="测试文档.docx"\r\n'
    f'Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n\r\n'
).encode('utf-8') + file_data + f'\r\n--{boundary}--\r\n'.encode('utf-8')

req = urllib.request.Request('http://localhost:5000/api/format', data=body_bytes)
req.add_header('Content-Type', f'multipart/form-data; boundary={boundary}')
try:
    with urllib.request.urlopen(req, timeout=30) as resp:
        result = json.loads(resp.read().decode('utf-8'))
        if result.get('success'):
            task_id = result['task_id']
            print(f'排版成功: task_id={task_id}')
            
            # 验证预览
            code2, body2 = fetch(f'http://localhost:5000/api/preview/{task_id}')
            if code2 == 200:
                prev = json.loads(body2)
                paras = prev['data']['paragraphs']
                # 检查关键段落
                checks = [
                    (0, '主标题居中', lambda p: p.get('alignment') == 'center'),
                    (1, '称呼行顶格', lambda p: p.get('indent_first') == 0 and p.get('alignment') == 'left'),
                    (2, '正文首行缩进', lambda p: p.get('indent_first') == 640),
                    (3, '一级标题缩进', lambda p: p.get('indent_first') == 640),
                ]
                all_ok = True
                for idx, desc, check in checks:
                    if idx < len(paras):
                        p = paras[idx]
                        ok = check(p)
                        status = 'OK' if ok else 'FAIL'
                        if not ok:
                            all_ok = False
                        print(f'  [{idx}] {desc}: {status} (align={p.get("alignment")}, indent={p.get("indent_first")})')
                if all_ok:
                    print('所有检查通过!')
                else:
                    print('有检查未通过')
            else:
                print(f'预览失败: {code2}')
        else:
            print(f'排版失败: {result}')
except Exception as e:
    print(f'排版请求失败: {e}')

# 关闭 EXE
proc.terminate()
time.sleep(1)
try:
    proc.kill()
except:
    pass
print('v13 EXE 已关闭')
