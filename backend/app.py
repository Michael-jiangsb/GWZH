#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
公文排版 Web 工具 v13 — 内联版（修复标题识别+称呼行+正文缩进）
- 前端页面：直接 serve frontend/index.html（含参数面板 + A4 预览弹窗）
- API 接口：/api/format 上传排版、/api/download/<task_id> 下载、/api/preview/<task_id> 预览、/api/defaults 默认参数
- 支持微信小程序和网页端同时调用

启动方式：
    python app.py
    然后浏览器打开 http://localhost:5000
"""

import os, sys, uuid, time, re, io

# ---------------------------------------------------------------
# 安全 print：兼容 Windows GBK 控制台和 PyInstaller EXE 环境
# 核心方法：直接向 stdout 的底层 buffer 写 UTF-8 bytes，绕过编码层
# ---------------------------------------------------------------
def _safe_print(*args, **kwargs):
    """将所有参数拼接后以 UTF-8 编码直接写入 stdout buffer，永不崩溃"""
    sep = kwargs.get('sep', ' ')
    end = kwargs.get('end', '\n')
    line = sep.join(str(a) for a in args) + end
    raw = line.encode('utf-8', errors='replace')
    # 方法1: 通过 buffer 直接写字节
    try:
        buf = getattr(sys.stdout, 'buffer', None)
        if buf is not None:
            buf.write(raw)
            buf.flush()
            return
    except Exception:
        pass
    # 方法2: os.write(1, ...) 直接写 fd=1
    try:
        os.write(1, raw)
        return
    except Exception:
        pass
    # 方法3: 降级为 ASCII，实在不行就沉默
    try:
        sys.stdout.write(line.encode('ascii', errors='replace').decode('ascii'))
    except Exception:
        pass

import builtins as _builtins
_builtins.print = _safe_print

from flask import Flask, request, jsonify, send_file, send_from_directory, after_this_request
from werkzeug.utils import secure_filename
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ============================================================
#  排版规范常量 (来自 format_gw.py)
# ============================================================

# 页边距 twips
MARGIN_TOP    = int(3.40 * 567)   # 1928
MARGIN_BOTTOM = int(3.00 * 567)   # 1701
MARGIN_LEFT   = int(2.70 * 567)   # 1531
MARGIN_RIGHT  = int(2.70 * 567)   # 1531
HEADER_DIST   = int(1.50 * 567)   # 851
FOOTER_DIST   = int(2.20 * 567)   # 1247

LINE_PT  = 30
LINE_TW  = LINE_PT * 20  # 600

# 字体
FONT_MAIN_TITLE   = '方正公文小标宋'
FONT_BODY         = '仿宋_GB2312'
FONT_H1           = '黑体'
FONT_H2           = '楷体_GB2312'
FONT_ATTACH_PAGE  = '黑体'
FONT_ATTACH_TITLE = '方正小标宋简体'
FONT_WESTERN      = 'Times New Roman'

# 字号（半磅）
SZ_MAIN_TITLE  = 44   # 22pt
SZ_BODY        = 32   # 16pt

# 缩进 twips
INDENT_2CHAR = 640
INDENT_LEFT_ATTACH_WRAP = 1954
INDENT_HANGING_ATTACH   = 339
INDENT_UNIT_DATE = 2078

# ============================================================
#  辅助函数 (来自 format_gw.py)
# ============================================================

def make_spacing(para, line_tw=LINE_TW, before=0, after=0):
    pPr = para._p.get_or_add_pPr()
    sp = pPr.find(qn('w:spacing'))
    if sp is not None:
        pPr.remove(sp)
    sp = OxmlElement('w:spacing')
    sp.set(qn('w:line'), str(line_tw))
    sp.set(qn('w:lineRule'), 'exact')
    sp.set(qn('w:before'), str(before))
    sp.set(qn('w:after'), str(after))
    pPr.insert(0, sp)

def make_indent(para, first_line=None, left=None, right=None, hanging=None):
    pPr = para._p.get_or_add_pPr()
    old_ind = pPr.find(qn('w:ind'))
    if old_ind is not None:
        pPr.remove(old_ind)
    if first_line is None and left is None and right is None and hanging is None:
        return
    ind = OxmlElement('w:ind')
    if first_line is not None:
        ind.set(qn('w:firstLine'), str(first_line))
    if left is not None:
        ind.set(qn('w:left'), str(left))
    if right is not None:
        ind.set(qn('w:right'), str(right))
    if hanging is not None:
        ind.set(qn('w:hanging'), str(hanging))
    pPr.insert(0, ind)

def set_font(para, east_asia, sz_half, bold=False, western=None):
    if western is None:
        western = FONT_WESTERN
    if not para.runs:
        para.add_run('')
    for run in para.runs:
        rPr = run._r.get_or_add_rPr()
        old_rf = rPr.find(qn('w:rFonts'))
        if old_rf is not None:
            rPr.remove(old_rf)
        rf = OxmlElement('w:rFonts')
        rf.set(qn('w:eastAsia'), east_asia)
        rf.set(qn('w:ascii'), western)
        rf.set(qn('w:hAnsi'), western)
        rf.set(qn('w:cs'), western)
        rPr.insert(0, rf)
        old_sz = rPr.find(qn('w:sz'))
        if old_sz is not None:
            rPr.remove(old_sz)
        old_szCs = rPr.find(qn('w:szCs'))
        if old_szCs is not None:
            rPr.remove(old_szCs)
        sz = OxmlElement('w:sz')
        sz.set(qn('w:val'), str(sz_half))
        szCs = OxmlElement('w:szCs')
        szCs.set(qn('w:val'), str(sz_half))
        rPr.append(sz)
        rPr.append(szCs)
        old_b = rPr.find(qn('w:b'))
        if old_b is not None:
            rPr.remove(old_b)
        if bold:
            b = OxmlElement('w:b')
            rPr.append(b)

def set_alignment(para, align_val):
    pPr = para._p.get_or_add_pPr()
    old_jc = pPr.find(qn('w:jc'))
    if old_jc is not None:
        pPr.remove(old_jc)
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), align_val)
    pPr.append(jc)

def rebuild_para_runs_by_period(para, text, title_len, title_ea, title_sz, body_ea, body_sz, western=None):
    if western is None:
        western = FONT_WESTERN
    for r in list(para.runs):
        r._r.getparent().remove(r._r)
    r0 = para.add_run(text[:title_len])
    rPr0 = r0._r.get_or_add_rPr()
    rf0 = OxmlElement('w:rFonts')
    rf0.set(qn('w:eastAsia'), title_ea)
    rf0.set(qn('w:ascii'), western)
    rf0.set(qn('w:hAnsi'), western)
    rf0.set(qn('w:cs'), western)
    rPr0.insert(0, rf0)
    sz0 = OxmlElement('w:sz')
    sz0.set(qn('w:val'), str(title_sz))
    szCs0 = OxmlElement('w:szCs')
    szCs0.set(qn('w:val'), str(title_sz))
    rPr0.append(sz0)
    rPr0.append(szCs0)
    if title_len < len(text):
        r1 = para.add_run(text[title_len:])
        rPr1 = r1._r.get_or_add_rPr()
        rf1 = OxmlElement('w:rFonts')
        rf1.set(qn('w:eastAsia'), body_ea)
        rf1.set(qn('w:ascii'), western)
        rf1.set(qn('w:hAnsi'), western)
        rf1.set(qn('w:cs'), western)
        rPr1.insert(0, rf1)
        sz1 = OxmlElement('w:sz')
        sz1.set(qn('w:val'), str(body_sz))
        szCs1 = OxmlElement('w:szCs')
        szCs1.set(qn('w:val'), str(body_sz))
        rPr1.append(sz1)
        rPr1.append(szCs1)

# ============================================================
#  标题识别 (来自 format_gw.py)
# ============================================================

def is_h1(text):
    return bool(re.match(r'^[一二三四五六七八九十]+[、．.]', text.strip()))

def is_h2(text):
    return bool(re.match(r'^（[一二三四五六七八九十]+）', text.strip()))

def is_h3(text):
    return bool(re.match(r'^\d+\uFF0E', text.strip()))

def is_h4(text):
    return bool(re.match(r'^（\d+）', text.strip()))

def is_date_line(text):
    t = text.strip()
    # 日期行特征：整行就是日期（如"2019年3月22日"），不超过15字
    return len(t) <= 15 and bool(re.match(r'^\d{4}年\d{1,2}月\d{1,2}日$', t))

def is_org_line(text):
    t = text.strip()
    return bool(re.search(r'(国资委|局|部|委|厅|处|公司|院|中心|办公室|委员会)$', t))

def is_attach_note(text):
    return bool(re.match(r'^附件[：:]\d+\.', text.strip()))

def is_attach_wrap(text):
    return bool(re.match(r'^\d+\.\s*\S', text.strip()))

def is_attach_page_title(text):
    return bool(re.match(r'^附件\d+$', text.strip()))

def is_empty_line(text):
    return not text.strip()

def classify_single(text):
    t = text.strip()
    if not t:
        return None
    if is_date_line(t):
        return 'date'
    if is_org_line(t):
        return 'org'
    if is_attach_page_title(t):
        return 'attach_page'
    if is_attach_note(t):
        return 'attach_note'
    if is_h1(t):
        return 'h1'
    if is_h2(t):
        return 'h2'
    if is_h3(t):
        return 'h3'
    if is_h4(t):
        return 'h4'
    return 'body'

# ============================================================
#  主流程 (来自 format_gw.py)
# ============================================================

def format_document(input_path, output_path, params=None):
    """
    排版主流程，支持自定义参数覆盖默认规范。

    params 字典支持以下键（均为可选，未传入则使用默认值）：
      margin_top: float (cm)     上边距
      margin_bottom: float (cm)  下边距
      margin_left: float (cm)    左边距
      margin_right: float (cm)   右边距
      header_dist: float (cm)    页眉距边
      footer_dist: float (cm)    页脚距边
      line_spacing: int (pt)     固定行距
      font_main_title: str       主标题字体
      font_body: str             正文字体
      font_h1: str               一级标题字体
      font_h2: str               二级标题字体
      font_west: str             西文字体
      sz_main_title: int (pt)    主标题字号
      sz_body: int (pt)          正文/标题字号
      indent_2char: int (twips)  首行缩进
    """
    if params is None:
        params = {}

    # 合并参数到全局常量（使用闭包方式传递给各步骤）
    global MARGIN_TOP, MARGIN_BOTTOM, MARGIN_LEFT, MARGIN_RIGHT
    global HEADER_DIST, FOOTER_DIST, LINE_PT, LINE_TW
    global FONT_MAIN_TITLE, FONT_BODY, FONT_H1, FONT_H2, FONT_WESTERN
    global SZ_MAIN_TITLE, SZ_BODY, INDENT_2CHAR

    # 保存原始值
    _orig = {
        'MARGIN_TOP': MARGIN_TOP, 'MARGIN_BOTTOM': MARGIN_BOTTOM,
        'MARGIN_LEFT': MARGIN_LEFT, 'MARGIN_RIGHT': MARGIN_RIGHT,
        'HEADER_DIST': HEADER_DIST, 'FOOTER_DIST': FOOTER_DIST,
        'LINE_PT': LINE_PT, 'LINE_TW': LINE_TW,
        'FONT_MAIN_TITLE': FONT_MAIN_TITLE, 'FONT_BODY': FONT_BODY,
        'FONT_H1': FONT_H1, 'FONT_H2': FONT_H2, 'FONT_WESTERN': FONT_WESTERN,
        'SZ_MAIN_TITLE': SZ_MAIN_TITLE, 'SZ_BODY': SZ_BODY,
        'INDENT_2CHAR': INDENT_2CHAR
    }

    try:
        # 应用参数覆盖
        if 'margin_top' in params:
            MARGIN_TOP = int(params['margin_top'] * 567)
        if 'margin_bottom' in params:
            MARGIN_BOTTOM = int(params['margin_bottom'] * 567)
        if 'margin_left' in params:
            MARGIN_LEFT = int(params['margin_left'] * 567)
        if 'margin_right' in params:
            MARGIN_RIGHT = int(params['margin_right'] * 567)
        if 'header_dist' in params:
            HEADER_DIST = int(params['header_dist'] * 567)
        if 'footer_dist' in params:
            FOOTER_DIST = int(params['footer_dist'] * 567)
        if 'line_spacing' in params:
            LINE_PT = int(params['line_spacing'])
            LINE_TW = LINE_PT * 20
        if 'font_main_title' in params:
            FONT_MAIN_TITLE = params['font_main_title']
        if 'font_body' in params:
            FONT_BODY = params['font_body']
        if 'font_h1' in params:
            FONT_H1 = params['font_h1']
        if 'font_h2' in params:
            FONT_H2 = params['font_h2']
        if 'font_west' in params:
            FONT_WESTERN = params['font_west']
        if 'sz_main_title' in params:
            SZ_MAIN_TITLE = int(params['sz_main_title']) * 2
        if 'sz_body' in params:
            SZ_BODY = int(params['sz_body']) * 2
        if 'indent_2char' in params:
            INDENT_2CHAR = int(params['indent_2char'])

        print(f'开始排版: {input_path}')
        if params:
            print(f'  自定义参数: {params}')

        doc = Document(input_path)

        step1_preprocess(doc)
        step2_classify(doc)
        step3_format(doc)
        step4_fix_attach_notes(doc)
        step5_fix_org_date(doc)
        step6_fix_attach_page(doc)
        step7_set_page_number(doc)
        set_page_setup(doc)

        doc.save(output_path)
        print(f'排版完成: {output_path}')

    finally:
        # 恢复原始值
        MARGIN_TOP, MARGIN_BOTTOM, MARGIN_LEFT, MARGIN_RIGHT = \
            _orig['MARGIN_TOP'], _orig['MARGIN_BOTTOM'], _orig['MARGIN_LEFT'], _orig['MARGIN_RIGHT']
        HEADER_DIST, FOOTER_DIST = _orig['HEADER_DIST'], _orig['FOOTER_DIST']
        LINE_PT, LINE_TW = _orig['LINE_PT'], _orig['LINE_TW']
        FONT_MAIN_TITLE, FONT_BODY, FONT_H1, FONT_H2, FONT_WESTERN = \
            _orig['FONT_MAIN_TITLE'], _orig['FONT_BODY'], _orig['FONT_H1'], _orig['FONT_H2'], _orig['FONT_WESTERN']
        SZ_MAIN_TITLE, SZ_BODY, INDENT_2CHAR = \
            _orig['SZ_MAIN_TITLE'], _orig['SZ_BODY'], _orig['INDENT_2CHAR']

def step1_preprocess(doc):
    print('  [1/7] 预处理：清理乱码 + 删除多余空白行...')
    for para in doc.paragraphs:
        for run in para.runs:
            t = run.text or ''
            if not t:
                continue
            cleaned = re.sub(
                r'[^\u4e00-\u9fff\u3000-\u303f\uff00-\uffef'
                r'\u0020-\u007e\u00a0'
                r'\n\r\u200b\u200c\u200d\u200e\u200f'
                r'\u2018\u2019\u201c\u201d\u2013\u2014]+',
                '', t)
            cleaned = re.sub(r'[ \u3000]+', ' ', cleaned)
            cleaned = cleaned.strip()
            if cleaned != t:
                run.text = cleaned
    remove_blank_lines(doc)

def remove_blank_lines(doc):
    paras = doc.paragraphs
    n = len(paras)
    is_empty_arr = [not p.text.strip() for p in paras]

    non_empty = []
    types = {}
    for i, p in enumerate(paras):
        t = p.text.strip()
        if not t:
            continue
        non_empty.append(i)
        types[i] = classify_single(t)

    to_remove = set()

    # 开头空行全删
    for i in range(n):
        if is_empty_arr[i]:
            to_remove.add(i)
        else:
            break

    # 结尾空行全删
    for i in range(n - 1, -1, -1):
        if is_empty_arr[i]:
            to_remove.add(i)
        else:
            break

    # 确定关键锚点
    # 主标题 = 第1个非空段
    main_title_end = non_empty[0] if non_empty else 0

    # 称呼行 = 第2个非空段，以"："结尾
    greeting_idx = None
    if len(non_empty) >= 2:
        t2 = paras[non_empty[1]].text.strip()
        if t2.endswith('：') or t2.endswith(':'):
            greeting_idx = non_empty[1]

    attach_start = None
    for i in non_empty:
        if types.get(i) in ('attach_note',):
            attach_start = i
            break

    org_date_start = None
    for i in non_empty:
        if types.get(i) in ('org', 'date'):
            org_date_start = i
            break

    attach_page_start = None
    for i in non_empty:
        if types.get(i) in ('attach_page',):
            attach_page_start = i
            break

    # 区域1: 主标题与称呼之间，保留1个空行
    gap_start = main_title_end + 1
    gap_end = greeting_idx if greeting_idx is not None else gap_start
    if gap_end > gap_start:
        empty_in_gap = [j for j in range(gap_start, gap_end) if is_empty_arr[j]]
        if len(empty_in_gap) > 1:
            for j in empty_in_gap[:-1]:
                to_remove.add(j)

    # 区域2: 正文区域（称呼->附件说明前），所有空行全删
    if greeting_idx is not None:
        content_start = greeting_idx + 1
        content_end = attach_start if attach_start is not None else (org_date_start if org_date_start else n)
        for i in range(content_start, content_end):
            if is_empty_arr[i]:
                to_remove.add(i)

    # 区域3: 正文与附件说明之间，保留1个空行
    if attach_start is not None:
        last_before_attach = -1
        for i in non_empty:
            if i < attach_start:
                last_before_attach = i
        if last_before_attach >= 0:
            empty_between = [j for j in range(last_before_attach + 1, attach_start) if is_empty_arr[j]]
            if len(empty_between) > 1:
                for j in empty_between[:-1]:
                    to_remove.add(j)

    # 区域4: 附件说明到单位日期之间，所有空行全删
    if attach_start is not None:
        a_end = org_date_start if org_date_start else (attach_page_start if attach_page_start else n)
        for i in range(attach_start + 1, a_end):
            if is_empty_arr[i]:
                to_remove.add(i)

    # 区域5: 附件区域与单位日期之间，保留1个空行
    if org_date_start is not None:
        last_before_org = -1
        for i in non_empty:
            if i < org_date_start:
                last_before_org = i
        if last_before_org >= 0:
            empty_between = [j for j in range(last_before_org + 1, org_date_start) if is_empty_arr[j]]
            if len(empty_between) > 1:
                for j in empty_between[:-1]:
                    to_remove.add(j)

    # 区域6: 单位日期与附件页之间，所有空行全删
    if org_date_start is not None and attach_page_start is not None:
        for i in range(org_date_start + 1, attach_page_start):
            if is_empty_arr[i]:
                to_remove.add(i)

    # 区域7: 附件页区域内，保留1个空行在附件N和附件标题之间
    if attach_page_start is not None:
        found_first_empty = False
        for i in range(attach_page_start + 1, n):
            if is_empty_arr[i]:
                if not found_first_empty:
                    found_first_empty = True
                else:
                    to_remove.add(i)
            else:
                break

    # 执行删除（从后往前）
    removed = 0
    for i in sorted(to_remove, reverse=True):
        if i < len(paras):
            el = paras[i]._element
            el.getparent().remove(el)
            removed += 1

    print(f'       删除了 {removed} 个多余空段')

def is_greeting_line(text):
    """判断是否为称呼行（如"各单位："、"各位领导："）"""
    t = text.strip()
    # 称呼行特征：较短（通常 ≤15 字），以中文冒号或英文冒号结尾
    return len(t) <= 15 and (t.endswith('：') or t.endswith(':'))

def step2_classify(doc):
    print('  [2/7] 标题识别与分类...')
    paras = doc.paragraphs
    n = len(paras)
    types = [None] * n
    non_empty = [(i, p) for i, p in enumerate(paras) if p.text.strip()]

    if not non_empty:
        doc._gw_types = types
        return

    # --- 第1步：确定主标题 ---
    # 主标题 = 第1个非空段（公文第一行）
    first_idx = non_empty[0][0]
    types[first_idx] = 'main_title'

    # --- 第2步：检测主标题后的称呼行 ---
    # 第2个非空段如果以"："结尾 → 称呼行
    greeting_idx = None
    if len(non_empty) >= 2:
        idx2 = non_empty[1][0]
        t2 = paras[idx2].text.strip()
        if is_greeting_line(t2):
            types[idx2] = 'greeting'
            greeting_idx = idx2

    # --- 第3步：其余段落正常分类 ---
    for idx, p in non_empty:
        if types[idx] is not None:
            continue
        t = p.text.strip()
        types[idx] = classify_single(t)

    # --- 第4步：修正 date 误判 ---
    # 如果某段被 classify_single 判为 'date'，但它实际是正文内容
    # （比如包含具体时间描述如"上午9：00"），需要修正为 body
    for idx, p in non_empty:
        if types[idx] != 'date':
            continue
        t = p.text.strip()
        # 真正的日期行特征：以日期开头或整行就是日期（如"2019年3月22日"）
        # 正文中嵌入日期（如"2019年3月27日（星期三）上午9：00"）不应判为日期行
        if not re.match(r'^\d{4}年\d{1,2}月\d{1,2}日$', t):
            # 不是纯日期行，检查它是否更像正文（包含逗号、括号、或位于正文区域）
            if greeting_idx is not None and idx > greeting_idx:
                # 在称呼行之后，且不是纯日期格式 → 正文
                types[idx] = 'body'

    # --- 第5步：处理附件换行 ---
    for k in range(len(non_empty)):
        i = non_empty[k][0]
        if types[i] != 'attach_note':
            continue
        if k + 1 < len(non_empty):
            nxt = non_empty[k + 1][0]
            nxt_t = paras[nxt].text.strip()
            if is_attach_wrap(nxt_t) and types[nxt] == 'body':
                types[nxt] = 'attach_wrap'

    doc._gw_types = types
    stats = {}
    for t in types:
        if t:
            stats[t] = stats.get(t, 0) + 1
    print(f'       分类完成，共 {len(non_empty)} 个非空段: {dict(stats)}')

def find_title_period(text):
    for j, ch in enumerate(text):
        if ch == '。':
            if j < len(text) - 1 and text[j+1:].strip():
                return j + 1
    return None

def step3_format(doc):
    print('  [3/7] 应用格式...')
    paras = doc.paragraphs
    types = doc._gw_types
    n = len(paras)
    stats = {}

    for i, p in enumerate(paras):
        tp = types[i]
        if tp is None:
            make_spacing(p, LINE_TW, 0, 0)
            continue

        t = p.text.strip()

        if tp == 'main_title':
            set_font(p, FONT_MAIN_TITLE, SZ_MAIN_TITLE)
            set_alignment(p, 'center')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p)

        elif tp == 'h1':
            period_pos = find_title_period(t)
            if period_pos is not None:
                rebuild_para_runs_by_period(p, t, period_pos, FONT_H1, SZ_BODY, FONT_BODY, SZ_BODY)
            else:
                set_font(p, FONT_H1, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, first_line=INDENT_2CHAR)

        elif tp == 'h2':
            period_pos = find_title_period(t)
            if period_pos is not None:
                rebuild_para_runs_by_period(p, t, period_pos, FONT_H2, SZ_BODY, FONT_BODY, SZ_BODY)
            else:
                set_font(p, FONT_H2, SZ_BODY)
            set_alignment(p, 'both')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, first_line=INDENT_2CHAR)

        elif tp == 'h3':
            period_pos = find_title_period(t)
            if period_pos is not None:
                rebuild_para_runs_by_period(p, t, period_pos, FONT_BODY, SZ_BODY, FONT_BODY, SZ_BODY)
            else:
                set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, first_line=INDENT_2CHAR)

        elif tp == 'h4':
            period_pos = find_title_period(t)
            if period_pos is not None:
                rebuild_para_runs_by_period(p, t, period_pos, FONT_BODY, SZ_BODY, FONT_BODY, SZ_BODY)
            else:
                set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, first_line=INDENT_2CHAR)

        elif tp == 'body':
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, first_line=INDENT_2CHAR)

        elif tp == 'greeting':
            # 称呼行（如"各单位："）：正文格式，顶格不缩进
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p)  # 顶格，不缩进

        elif tp == 'attach_note':
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, first_line=INDENT_2CHAR)

        elif tp == 'attach_wrap':
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, left=INDENT_LEFT_ATTACH_WRAP, hanging=INDENT_HANGING_ATTACH)

        elif tp == 'date':
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'right')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, left=INDENT_UNIT_DATE, right=1284, hanging=1440)

        elif tp == 'org':
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'right')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, left=INDENT_UNIT_DATE, right=1600, hanging=1440)

        elif tp == 'attach_page':
            set_font(p, FONT_ATTACH_PAGE, SZ_BODY, bold=False)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p)

        stats[tp] = stats.get(tp, 0) + 1

    print(f'       类型统计: {dict(stats)}')

def step4_fix_attach_notes(doc):
    print('  [4/7] 修正附件说明格式...')
    found = 0
    for p in doc.paragraphs:
        t = p.text.strip()
        if not is_attach_note(t):
            continue
        new_t = re.sub(r'^(附件)[：:]\s*', r'\1：', t)
        if new_t != t:
            for r in p.runs:
                r.text = ''
            if p.runs:
                p.runs[0].text = new_t
            else:
                p.add_run(new_t)
        found += 1
    print(f'       修正了 {found} 条附件说明')

def step5_fix_org_date(doc):
    print('  [5/7] 修正单位+日期格式...')
    paras = doc.paragraphs
    n = len(paras)
    date_idx = None
    org_idx = None

    for i, p in enumerate(paras):
        t = p.text.strip()
        if is_date_line(t):
            date_idx = i
        if is_org_line(t) and i >= n - 10:
            org_idx = i

    if date_idx is not None:
        p = paras[date_idx]
        set_font(p, FONT_BODY, SZ_BODY)
        set_alignment(p, 'right')
        make_spacing(p, LINE_TW, 0, 0)
        make_indent(p, left=INDENT_UNIT_DATE, right=1284, hanging=1440)
        print(f'       日期行[{date_idx}]已右对齐')

    if org_idx is not None:
        p = paras[org_idx]
        set_font(p, FONT_BODY, SZ_BODY)
        set_alignment(p, 'right')
        make_spacing(p, LINE_TW, 0, 0)
        make_indent(p, left=INDENT_UNIT_DATE, right=1600, hanging=1440)
        print(f'       单位行[{org_idx}]已右对齐')
    else:
        print(f'       [!] 未找到单位行')

def step6_fix_attach_page(doc):
    print('  [6/7] 格式化附件页...')
    paras = doc.paragraphs
    n = len(paras)
    attach_page_idxs = []
    for i, p in enumerate(paras):
        t = p.text.strip()
        if is_attach_page_title(t):
            attach_page_idxs.append(i)

    if not attach_page_idxs:
        print('       [i] 未发现附件页标题')
        return

    for idx in attach_page_idxs:
        p = paras[idx]
        set_font(p, FONT_ATTACH_PAGE, SZ_BODY, bold=False)
        set_alignment(p, 'left')
        make_spacing(p, LINE_TW, 0, 0)
        make_indent(p)
        if idx > 0:
            prev_p = paras[idx - 1]
            if prev_p.runs:
                r = prev_p.runs[-1]
            else:
                r = prev_p.add_run('')
            br = OxmlElement('w:br')
            br.set(qn('w:type'), 'page')
            r._r.append(br)
        print(f'       附件页[{idx}]：{p.text.strip()}')

    for idx in attach_page_idxs:
        after_title = False
        for j in range(idx + 1, n):
            p = paras[j]
            t = p.text.strip()
            if not t:
                make_spacing(p, LINE_TW, 0, 0)
                continue
            if is_attach_page_title(t):
                break
            if not after_title:
                set_font(p, FONT_ATTACH_TITLE, SZ_MAIN_TITLE)
                set_alignment(p, 'center')
                make_spacing(p, LINE_TW, 0, 0)
                make_indent(p)
                after_title = True
                print(f'       附件页内标题[{j}]：{t[:30]} -> {FONT_ATTACH_TITLE} {SZ_MAIN_TITLE//2}pt 居中')
                continue
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, first_line=INDENT_2CHAR)

def step7_set_page_number(doc):
    print('  [7/7] 设置页码...')
    try:
        for sec in doc.sections:
            sec.different_first_page_header_footer = False
            sec.different_odd_even_pages = False
            footer = sec.footer
            for p in footer.paragraphs:
                p.clear()
            if len(footer.paragraphs) == 0:
                footer.add_paragraph()
            fp = footer.paragraphs[0]
            fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = fp.add_run('')
            rPr = run._r.get_or_add_rPr()
            rf = OxmlElement('w:rFonts')
            rf.set(qn('w:eastAsia'), '宋体')
            rf.set(qn('w:ascii'), 'Times New Roman')
            rf.set(qn('w:hAnsi'), 'Times New Roman')
            rPr.append(rf)
            sz = OxmlElement('w:sz')
            sz.set(qn('w:val'), '24')
            szCs = OxmlElement('w:szCs')
            szCs.set(qn('w:val'), '24')
            rPr.append(sz)
            rPr.append(szCs)
            dash_before = fp.add_run('—')
            rPr1 = dash_before._r.get_or_add_rPr()
            rf1 = OxmlElement('w:rFonts')
            rf1.set(qn('w:eastAsia'), '宋体')
            rf1.set(qn('w:ascii'), 'Times New Roman')
            rf1.set(qn('w:hAnsi'), 'Times New Roman')
            rPr1.append(rf1)
            fld_char_begin = OxmlElement('w:fldChar')
            fld_char_begin.set(qn('w:fldCharType'), 'begin')
            run_page = fp.add_run()
            run_page._r.append(fld_char_begin)
            instr = OxmlElement('w:instrText')
            instr.set(qn('xml:space'), 'preserve')
            instr.text = ' PAGE '
            run_instr = fp.add_run()
            run_instr._r.append(instr)
            fld_char_end = OxmlElement('w:fldChar')
            fld_char_end.set(qn('w:fldCharType'), 'end')
            run_end = fp.add_run()
            run_end._r.append(fld_char_end)
            dash_after = fp.add_run('—')
            rPr2 = dash_after._r.get_or_add_rPr()
            rf2 = OxmlElement('w:rFonts')
            rf2.set(qn('w:eastAsia'), '宋体')
            rf2.set(qn('w:ascii'), 'Times New Roman')
            rf2.set(qn('w:hAnsi'), 'Times New Roman')
            rPr2.append(rf2)
        print('       页码已设置：—PAGE—，宋体小四，西文Times New Roman')
    except Exception as e:
        print(f'       [!] 页码设置失败: {e}')

def set_page_setup(doc):
    print('  [页面] 设置页边距/页眉页脚距离...')
    for sec in doc.sections:
        body = doc.element.body
        sectPr = body.find(qn('w:sectPr'))
        if sectPr is None:
            continue
        old_pg = sectPr.find(qn('w:pgMar'))
        if old_pg is not None:
            sectPr.remove(old_pg)
        pg = OxmlElement('w:pgMar')
        pg.set(qn('w:top'), str(MARGIN_TOP))
        pg.set(qn('w:bottom'), str(MARGIN_BOTTOM))
        pg.set(qn('w:left'), str(MARGIN_LEFT))
        pg.set(qn('w:right'), str(MARGIN_RIGHT))
        pg.set(qn('w:header'), str(HEADER_DIST))
        pg.set(qn('w:footer'), str(FOOTER_DIST))
        sectPr.insert(0, pg)
    print(f'       页边距 上{MARGIN_TOP/567:.1f}cm 下{MARGIN_BOTTOM/567:.1f}cm 左{MARGIN_LEFT/567:.1f}cm 右{MARGIN_RIGHT/567:.1f}cm')
    print(f'       页眉{HEADER_DIST/567:.1f}cm 页脚{FOOTER_DIST/567:.1f}cm')

# ============================================================
#  Flask 应用配置
# ============================================================

# PyInstaller 打包后 __file__ 指向 _MEIPASS，前端文件在 _MEIPASS/frontend/
# uploads/results 目录必须放在可写位置，不能放在只读的 _MEIPASS 中
if getattr(sys, 'frozen', False):
    BASE_DIR = sys._MEIPASS
    FRONTEND_DIR = os.path.join(BASE_DIR, 'frontend')
    WORK_DIR = os.path.join(os.environ.get('TEMP', os.path.expanduser('~')), 'gw-formatter')
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    FRONTEND_DIR = os.path.join(BASE_DIR, '..', 'frontend')
    WORK_DIR = os.path.dirname(os.path.abspath(__file__))

app = Flask(__name__)

UPLOAD_FOLDER  = os.path.join(WORK_DIR, 'uploads')
RESULT_FOLDER  = os.path.join(WORK_DIR, 'results')
ALLOWED_EXT    = {'docx'}
MAX_FILE_SIZE  = 20 * 1024 * 1024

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

# ============================================================
#  排版预览 — 提取文档结构化数据
# ============================================================

def extract_doc_preview(docx_path):
    """从排版后的 docx 提取预览数据，返回 JSON 结构"""
    doc = Document(docx_path)
    paragraphs = []

    for para in doc.paragraphs:
        text = para.text
        if not text.strip():
            # 保留空行信息用于渲染间距
            paragraphs.append({'text': '', 'is_empty': True})
            continue

        # 提取字体信息（从第一个 run 获取，因为排版后段落内 run 字体统一）
        font_ea = '仿宋_GB2312'
        font_west = 'Times New Roman'
        size_pt = 16
        bold = False
        alignment = 'left'
        indent_first = 0  # twips

        if para.runs:
            run = para.runs[0]
            rPr = run._r.find(qn('w:rPr'))
            if rPr is not None:
                rf = rPr.find(qn('w:rFonts'))
                if rf is not None:
                    font_ea = rf.get(qn('w:eastAsia'), '仿宋_GB2312')
                    font_west = rf.get(qn('w:ascii'), 'Times New Roman')
                sz = rPr.find(qn('w:sz'))
                if sz is not None:
                    size_pt = int(sz.get(qn('w:val'), '32')) // 2
                bold = rPr.find(qn('w:b')) is not None

        # 提取段落对齐
        pPr = para._p.find(qn('w:pPr'))
        if pPr is not None:
            jc = pPr.find(qn('w:jc'))
            if jc is not None:
                jc_val = jc.get(qn('w:val'))
                align_map = {
                    'left': 'left', 'right': 'right',
                    'center': 'center', 'both': 'justify',
                    'distribute': 'justify'
                }
                alignment = align_map.get(jc_val, 'left')

            # 提取缩进
            ind = pPr.find(qn('w:ind'))
            if ind is not None:
                fl = ind.get(qn('w:firstLine'))
                if fl is not None:
                    indent_first = int(fl)
                # 悬挂缩进
                hang = ind.get(qn('w:hanging'))
                if hang is not None:
                    indent_first = -int(hang)

        paragraphs.append({
            'text': text,
            'is_empty': False,
            'font_ea': font_ea,
            'font_west': font_west,
            'size_pt': size_pt,
            'bold': bold,
            'alignment': alignment,
            'indent_first': indent_first
        })

    # 提取页面设置
    page_setup = {
        'margin_top_cm': 3.4,
        'margin_bottom_cm': 3.0,
        'margin_left_cm': 2.7,
        'margin_right_cm': 2.7
    }
    body = doc.element.body
    sectPr = body.find(qn('w:sectPr'))
    if sectPr is not None:
        pg = sectPr.find(qn('w:pgMar'))
        if pg is not None:
            page_setup['margin_top_cm'] = round(int(pg.get(qn('w:top'), '1928')) / 567, 1)
            page_setup['margin_bottom_cm'] = round(int(pg.get(qn('w:bottom'), '1701')) / 567, 1)
            page_setup['margin_left_cm'] = round(int(pg.get(qn('w:left'), '1531')) / 567, 1)
            page_setup['margin_right_cm'] = round(int(pg.get(qn('w:right'), '1531')) / 567, 1)

    return {
        'page_setup': page_setup,
        'paragraph_count': len([p for p in paragraphs if not p.get('is_empty')]),
        'total_paragraphs': len(paragraphs),
        'paragraphs': paragraphs
    }


@app.route('/api/preview/<task_id>', methods=['GET'])
def preview_doc(task_id):
    """返回排版后文档的结构化预览数据"""
    if not task_id.isalnum():
        return jsonify({'error': '无效的 task_id'}), 400

    for f in os.listdir(RESULT_FOLDER):
        if f.startswith(task_id) and f.endswith('.docx'):
            fpath = os.path.join(RESULT_FOLDER, f)
            try:
                data = extract_doc_preview(fpath)
                return jsonify({'success': True, 'data': data})
            except Exception as e:
                return jsonify({'success': False, 'error': f'预览数据提取失败: {str(e)}'}), 500

    return jsonify({'success': False, 'error': '文件不存在或已过期'}), 404


@app.after_request
def add_cors(response):
    response.headers['Access-Control-Allow-Origin']  = '*'
    response.headers['Access-Control-Allow-Methods'] = 'GET,POST,OPTIONS'
    response.headers['Access-Control-Allow-Headers'] = 'Content-Type,Authorization'
    return response

@app.route('/')
def index():
    return send_from_directory(FRONTEND_DIR, 'index.html')

@app.route('/<path:filename>')
def static_files(filename):
    filepath = os.path.join(FRONTEND_DIR, filename)
    if os.path.isfile(filepath):
        return send_from_directory(FRONTEND_DIR, filename)
    return jsonify({'error': 'Not found', 'filename': filename}), 404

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

    # 解析自定义排版参数
    params = None
    if 'params' in request.form:
        try:
            import json
            params = json.loads(request.form['params'])
        except Exception:
            pass
    elif request.is_json:
        body = request.get_json(silent=True) or {}
        params = body.get('params')

    task_id   = str(uuid.uuid4()).replace('-', '')[:16]
    safe_name = secure_filename(file.filename)
    in_path   = os.path.join(UPLOAD_FOLDER, f'{task_id}_input_{safe_name}')
    out_name  = safe_name.replace('.docx', '_排版后.docx')
    out_path  = os.path.join(RESULT_FOLDER, f'{task_id}_output_{out_name}')

    try:
        file.save(in_path)
        format_document(in_path, out_path, params)
        try:
            os.remove(in_path)
        except Exception:
            pass
        cleanup_old_files(RESULT_FOLDER)

        return jsonify({
            'success':  True,
            'task_id':  task_id,
            'filename': out_name,
            'download': f'/api/download/{task_id}',
            'preview':  f'/api/preview/{task_id}',
            'message':  '排版完成'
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

@app.route('/api/status/<task_id>', methods=['GET'])
def check_status(task_id):
    if not task_id.isalnum():
        return jsonify({'error': '无效的 task_id'}), 400
    for f in os.listdir(RESULT_FOLDER):
        if f.startswith(task_id):
            return jsonify({'status': 'done', 'task_id': task_id})
    return jsonify({'status': 'not_found', 'task_id': task_id}), 404

@app.route('/api/defaults', methods=['GET'])
def get_defaults():
    """返回当前默认排版参数"""
    return jsonify({
        'success': True,
        'data': {
            'margin_top': 3.4,
            'margin_bottom': 3.0,
            'margin_left': 2.7,
            'margin_right': 2.7,
            'header_dist': 1.5,
            'footer_dist': 2.2,
            'line_spacing': LINE_PT,
            'font_main_title': FONT_MAIN_TITLE,
            'font_body': FONT_BODY,
            'font_h1': FONT_H1,
            'font_h2': FONT_H2,
            'font_west': FONT_WESTERN,
            'sz_main_title': SZ_MAIN_TITLE // 2,
            'sz_body': SZ_BODY // 2,
            'indent_2char': INDENT_2CHAR
        }
    })

if __name__ == '__main__':
    print("=" * 55)
    print("  \u673a\u5173\u516c\u6587\u6392\u7248\u5de5\u5177 v13 (\u4fee\u590d\u6807\u9898\u8bc6\u522b+\u79f0\u547c\u884c+\u6b63\u6587\u7f29\u8fdb)")
    print("=" * 55)
    print(f"  \u524d\u7aef\u9875\u9762: http://localhost:5000")
    print(f"  \u6392\u7248\u63a5\u53e3: POST /api/format")
    print(f"  \u9884\u89c8\u63a5\u53e3: GET  /api/preview/<task_id>")
    print(f"  \u9ed8\u8ba4\u53c2\u6570: GET  /api/defaults")
    print("=" * 55)
    app.run(host='0.0.0.0', port=5000, debug=False)
