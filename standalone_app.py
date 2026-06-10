#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
机关公文排版工具 - 独立运行版
内嵌前端页面，双击即可运行
"""

import os
import sys
import uuid
import time
import threading
import webbrowser
from flask import Flask, request, jsonify, send_file, after_this_request
from werkzeug.utils import secure_filename

# ============================================================
# 内嵌前端 HTML
# ============================================================
FRONTEND_HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>机关公文排版工具</title>
<style>
*, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
:root {
  --bg: #f5f5f0; --card: #ffffff; --primary: #1a5f3c;
  --primary-light: #e8f5e9; --text: #2c2c2c; --text-secondary: #666666;
  --border: #e0e0d8; --red: #c0392b; --red-bg: #fdf0ed; --success: #27ae60;
  --radius: 10px; --radius-sm: 6px;
}
body {
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", sans-serif;
  background: var(--bg); color: var(--text); min-height: 100vh; line-height: 1.6;
}
.container { max-width: 780px; margin: 0 auto; padding: 40px 20px 60px; }
.header { text-align: center; margin-bottom: 36px; }
.header h1 { font-size: 26px; font-weight: 600; color: var(--text); margin-bottom: 8px; letter-spacing: 1px; }
.header p { font-size: 14px; color: var(--text-secondary); }
.card { background: var(--card); border-radius: var(--radius); border:1px solid var(--border); padding: 24px; margin-bottom: 20px; }
.upload-zone { border:2px dashed var(--border); border-radius: var(--radius); padding: 48px 24px; text-align: center; cursor: pointer; transition: all 0.2s; background: #fafaf7; }
.upload-zone:hover, .upload-zone.dragover { border-color: var(--primary); background: var(--primary-light); }
.upload-icon { width: 52px; height: 52px; margin: 0 auto 16px; border-radius: 50%; background: var(--primary-light); display: flex; align-items: center; justify-content: center; }
.upload-icon svg { width: 26px; height: 26px; stroke: var(--primary); }
.upload-zone h3 { font-size: 16px; font-weight: 500; color: var(--text); margin-bottom: 6px; }
.upload-zone p { font-size: 13px; color: var(--text-secondary); }
.file-name { display: none; align-items: center; justify-content: center; gap: 10px; padding: 12px 16px; background: var(--primary-light); border-radius: var(--radius-sm); margin-top: 16px; font-size: 14px; color: var(--primary); font-weight: 500; }
.file-name.show { display: flex; }
.file-name .remove-btn { background: none; border: none; color: var(--text-secondary); cursor: pointer; font-size: 18px; line-height: 1; padding: 0 4px; }
.file-name .remove-btn:hover { color: var(--red); }
.btn { display: inline-flex; align-items: center; justify-content: center; gap: 8px; width: 100%; padding: 14px 24px; border: none; border-radius: var(--radius-sm); font-size: 16px; font-weight: 500; cursor: pointer; transition: all 0.2s; }
.btn-primary { background: var(--primary); color: #fff; }
.btn-primary:hover:not(:disabled) { opacity: 0.9; }
.btn-primary:disabled { opacity: 0.5; cursor: not-allowed; }
.btn-download { background: #fff; color: var(--primary); border:1.5px solid var(--primary); margin-top: 12px; }
.btn-download:hover { background: var(--primary-light); }
.btn-row { margin-top: 20px; }
.status { display: none; padding: 14px 18px; border-radius: var(--radius-sm); font-size: 14px; margin-top: 16px; }
.status.show { display: block; }
.status.loading { background: #e3f2fd; color: #1565c0; border: 1px solid #bbdefb; }
.status.success { background: var(--primary-light); color: var(--primary); border: 1px solid #c8e6c9; }
.status.error { background: var(--red-bg); color: var(--red); border: 1px solid #f5c6cb; }
.progress-wrap { display: none; margin-top: 20px; }
.progress-wrap.show { display: block; }
.progress-bar { width: 100%; height: 6px; background: #e0e0d8; border-radius: 3px; overflow: hidden; }
.progress-bar .fill { height: 100%; background: var(--primary); border-radius: 3px; width: 0; transition: width 0.3s ease; }
.progress-text { font-size: 13px; color: var(--text-secondary); margin-top: 8px; text-align: center; }
.spec-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 12px; }
.spec-item { padding: 14px 16px; background: #fafaf7; border-radius: var(--radius-sm); border:1px solid var(--border); }
.spec-item h4 { font-size: 12px; font-weight: 500; color: var(--text-secondary); text-transform: uppercase; letter-spacing: 0.5px; margin-bottom: 6px; }
.spec-item .value { font-size: 15px; font-weight: 500; color: var(--text); }
.spec-item .sub { font-size: 12px; color: var(--text-secondary); margin-top: 2px; }
.section-title { font-size: 15px; font-weight: 600; color: var(--text); margin-bottom: 16px; display: flex; align-items: center; gap: 8px; }
.section-title::before { content: ''; display: inline-block; width: 4px; height: 16px; background: var(--primary); border-radius: 2px; }
.result-card { display: none; }
.result-card.show { display: block; }
.result-summary { display: flex; align-items: center; gap: 12px; padding: 14px 18px; background: var(--primary-light); border-radius: var(--radius-sm); margin-bottom: 16px; font-size: 14px; color: var(--primary); font-weight: 500; }
.result-summary svg { width: 22px; height: 22px; flex-shrink: 0; }
.footer { text-align: center; margin-top: 40px; font-size: 12px; color: #bbb; }
input[type="file"] { display: none; }
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <h1>机关公文排版工具</h1>
    <p>上传 Word 文档，一键自动排版为规范格式</p>
  </div>
  <div class="card">
    <div class="upload-zone" id="uploadZone" onclick="document.getElementById('fileInput').click()">
      <div class="upload-icon">
        <svg viewBox="0 0 24 24" fill="none" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">
          <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
          <polyline points="14 2 14 8 20 8"/>
          <line x1="12" y1="18" x2="12" y2="12"/>
          <line x1="9" y1="15" x2="12" y2="12"/>
          <line x1="15" y1="15" x2="12" y2="12"/>
        </svg>
      </div>
      <h3>点击上传或拖拽文件到此处</h3>
      <p>仅支持 .docx 格式，最大 20MB</p>
    </div>
    <input type="file" id="fileInput" accept=".docx" onchange="handleFileSelect(event)">
    <div class="file-name" id="fileName">
      <span id="fileNameText"></span>
      <button class="remove-btn" onclick="clearFile(event)" title="移除">&times;</button>
    </div>
    <div class="btn-row">
      <button class="btn btn-primary" id="submitBtn" disabled onclick="submitFormat()">开始排版</button>
    </div>
    <div class="progress-wrap" id="progressWrap">
      <div class="progress-bar"><div class="fill" id="progressFill"></div></div>
      <p class="progress-text" id="progressText">准备中...</p>
    </div>
    <div class="status" id="statusMsg"></div>
    <div class="result-card" id="resultCard">
      <div class="result-summary" id="resultSummary"></div>
      <button class="btn btn-download" id="downloadBtn" onclick="downloadResult()">下载排版后文档</button>
    </div>
  </div>
  <div class="card">
    <div class="section-title">当前排版规范</div>
    <div class="spec-grid">
      <div class="spec-item"><h4>页边距</h4><div class="value">上 3.4cm · 下 3.0cm</div><div class="sub">左 2.7cm · 右 2.7cm</div></div>
      <div class="spec-item"><h4>版式</h4><div class="value">页眉距边 1.5cm</div><div class="sub">页脚距边 2.2cm</div></div>
      <div class="spec-item"><h4>段落</h4><div class="value">两端对齐 · 首行缩进2字符</div><div class="sub">固定行距 30磅 · 段前段后 0</div></div>
      <div class="spec-item"><h4>正文字体</h4><div class="value">仿宋_GB2312 + Times New Roman</div><div class="sub">三号(16pt) · 常规字形</div></div>
      <div class="spec-item"><h4>主标题</h4><div class="value">方正小标宋简体 二号(22pt)</div><div class="sub">不加粗 · 居中</div></div>
      <div class="spec-item"><h4>一级标题「一、」</h4><div class="value">黑体 三号(16pt)</div></div>
      <div class="spec-item"><h4>二级标题「（一）」</h4><div class="value">楷体_GB2312 三号(16pt)</div></div>
      <div class="spec-item"><h4>三/四级标题</h4><div class="value">仿宋_GB2312 三号(16pt)</div><div class="sub">三级序号用中文圆点</div></div>
    </div>
  </div>
  <div class="footer">公文排版工具 · 依据党政机关公文格式规范</div>
</div>
<script>
var API_BASE = window.location.origin;
var selectedFile = null;
var currentTaskId = null;

document.getElementById('uploadZone').addEventListener('dragover', function(e) { e.preventDefault(); this.classList.add('dragover'); });
document.getElementById('uploadZone').addEventListener('dragleave', function(e) { e.preventDefault(); this.classList.remove('dragover'); });
document.getElementById('uploadZone').addEventListener('drop', function(e) { e.preventDefault(); this.classList.remove('dragover'); if(e.dataTransfer.files.length>0) setFile(e.dataTransfer.files[0]); });

function handleFileSelect(event) { if(event.target.files.length>0) setFile(event.target.files[0]); }

function setFile(file) {
  if(!file.name.endsWith('.docx')) { showStatus('仅支持 .docx 格式文件','error'); return; }
  if(file.size>20*1024*1024) { showStatus('文件大小不能超过 20MB','error'); return; }
  selectedFile=file;
  document.getElementById('fileNameText').textContent=file.name+' ('+formatSize(file.size)+')';
  document.getElementById('fileName').classList.add('show');
  document.getElementById('submitBtn').disabled=false;
  resetResult();
}
function clearFile(e) { e.stopPropagation(); selectedFile=null; document.getElementById('fileInput').value=''; document.getElementById('fileName').classList.remove('show'); document.getElementById('submitBtn').disabled=true; resetResult(); }
function resetResult() { document.getElementById('resultCard').classList.remove('show'); document.getElementById('progressWrap').classList.remove('show'); var s=document.getElementById('statusMsg'); s.className='status'; s.textContent=''; currentTaskId=null; }
function formatSize(b) { if(b<1024)return b+' B'; if(b<1024*1024)return(b/1024).toFixed(1)+' KB'; return(b/(1024*1024)).toFixed(1)+' MB'; }
function showStatus(msg,type) { var s=document.getElementById('statusMsg'); s.textContent=msg; s.className='status show '+type; }

function submitFormat() {
  if(!selectedFile) return;
  document.getElementById('submitBtn').disabled=true;
  var s=document.getElementById('statusMsg'); s.className='status';
  document.getElementById('resultCard').classList.remove('show');
  var pw=document.getElementById('progressWrap'); pw.classList.add('show');
  document.getElementById('progressFill').style.width='0%';
  document.getElementById('progressText').textContent='正在上传文档...';
  var pct=0, timer=setInterval(function(){pct+=Math.random()*18;if(pct>=90){pct=90;clearInterval(timer);}document.getElementById('progressFill').style.width=pct+'%';if(pct>60)document.getElementById('progressText').textContent='正在排版中...';else if(pct>30)document.getElementById('progressText').textContent='正在分析文档结构...';},400);
  var fd=new FormData(); fd.append('document',selectedFile);
  fetch(API_BASE+'/api/format',{method:'POST',body:fd})
  .then(function(r){return r.json().then(function(d){return{status:r.status,data:d};});})
  .then(function(r){clearInterval(timer);document.getElementById('progressFill').style.width='100%';document.getElementById('progressText').textContent='排版完成';
    if(r.status===200&&r.data.success){showStatus('排版成功！点击下方按钮下载文档','success');currentTaskId=r.data.task_id;
      document.getElementById('resultSummary').innerHTML='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg>文件「'+r.data.filename+'」排版完成';
      document.getElementById('resultCard').classList.add('show');
    }else{showStatus(r.data.error||'排版失败','error');}
  })
  .catch(function(){clearInterval(timer);showStatus('网络错误，请重试','error');})
  .finally(function(){document.getElementById('submitBtn').disabled=false;setTimeout(function(){document.getElementById('progressWrap').classList.remove('show');},1500);});
}
function downloadResult(){if(!currentTaskId)return;var a=document.createElement('a');a.href=API_BASE+'/api/download/'+currentTaskId;a.download='排版后文档.docx';document.body.appendChild(a);a.click();document.body.removeChild(a);setTimeout(function(){document.getElementById('resultCard').classList.remove('show');currentTaskId=null;},1000);}
</script>
</body>
</html>"""

# ============================================================
# 排版核心逻辑导入
# ============================================================
# 尝试从同目录导入 format_gw，如果失败则提示
try:
    from format_gw import format_document
except ImportError:
    # 如果 format_gw.py 不在同一目录，尝试从 backend 目录导入
    import importlib.util
    spec = importlib.util.spec_from_file_location(
        "format_gw",
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "format_gw.py")
    )
    if spec and os.path.exists(spec.origin):
        format_gw = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(format_gw)
        format_document = format_gw.format_document
    else:
        raise ImportError("无法找到 format_gw.py，请确保该文件与本程序在同一目录")

# ============================================================
# Flask 应用
# ============================================================
app = Flask(__name__)

# 获取程序所在目录（兼容 PyInstaller 打包）
if getattr(sys, 'frozen', False):
    BASE_DIR = sys._MEIPASS
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

UPLOAD_FOLDER = os.path.join(BASE_DIR, 'gw_uploads')
RESULT_FOLDER = os.path.join(BASE_DIR, 'gw_results')
ALLOWED_EXT = {'docx'}
MAX_FILE_SIZE = 20 * 1024 * 1024

app.config['MAX_CONTENT_LENGTH'] = MAX_FILE_SIZE
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(RESULT_FOLDER, exist_ok=True)


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXT


def cleanup_old_files(folder, max_age=3600):
    now = time.time()
    for f in os.listdir(folder):
        fp = os.path.join(folder, f)
        try:
            if os.path.isfile(fp) and now - os.path.getmtime(fp) > max_age:
                os.remove(fp)
        except Exception:
            pass


@app.after_request
def add_cors(response):
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Methods'] = 'GET,POST,OPTIONS'
    response.headers['Access-Control-Allow-Headers'] = 'Content-Type,Authorization'
    return response


@app.route('/')
def index():
    return FRONTEND_HTML


@app.route('/api/format', methods=['POST', 'OPTIONS'])
def format_doc():
    if request.method == 'OPTIONS':
        return jsonify({}), 200

    if 'document' not in request.files:
        return jsonify({'success': False, 'error': '未找到上传文件，字段名应为 document'}), 400

    file = request.files['document']
    if file.filename == '':
        return jsonify({'success': False, 'error': '文件名为空'}), 400
    if not allowed_file(file.filename):
        return jsonify({'success': False, 'error': '仅支持 .docx 格式'}), 400

    task_id = str(uuid.uuid4()).replace('-', '')[:16]
    safe_name = secure_filename(file.filename)
    in_path = os.path.join(UPLOAD_FOLDER, f'{task_id}_input_{safe_name}')
    out_name = safe_name.replace('.docx', '_排版后.docx')
    out_path = os.path.join(RESULT_FOLDER, f'{task_id}_output_{out_name}')

    try:
        file.save(in_path)
        format_document(in_path, out_path)

        try:
            os.remove(in_path)
        except Exception:
            pass

        cleanup_old_files(RESULT_FOLDER)

        return jsonify({
            'success': True,
            'task_id': task_id,
            'filename': out_name,
            'download': f'/api/download/{task_id}',
            'message': '排版完成'
        })

    except Exception as e:
        for p in [in_path, out_path]:
            try:
                if os.path.exists(p):
                    os.remove(p)
            except Exception:
                pass
        return jsonify({'success': False, 'error': str(e)}), 500


@app.route('/api/download/<task_id>', methods=['GET'])
def download_result(task_id):
    if not task_id.isalnum():
        return jsonify({'error': '无效的 task_id'}), 400

    for f in os.listdir(RESULT_FOLDER):
        if f.startswith(task_id):
            fpath = os.path.join(RESULT_FOLDER, f)
            display_name = f.split('_output_', 1)[-1] if '_output_' in f else f

            @after_this_request
            def remove_file(response, path=fpath):
                try:
                    os.remove(path)
                except Exception:
                    pass
                return response

            return send_file(
                fpath,
                as_attachment=True,
                download_name=display_name,
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            )

    return jsonify({'error': '文件不存在或已过期'}), 404


# ============================================================
# 主入口
# ============================================================
def open_browser(port):
    time.sleep(1.5)
    webbrowser.open(f'http://localhost:{port}')


def main():
    port = 5000
    print('=' * 55)
    print('  机关公文排版工具 (独立版)')
    print('=' * 55)
    print(f'  前端页面: http://localhost:{port}')
    print(f'  如需停止服务，请关闭此窗口')
    print('=' * 55)

    threading.Thread(target=open_browser, args=(port,), daemon=True).start()
    app.run(host='0.0.0.0', port=port, debug=False)


if __name__ == '__main__':
    main()
