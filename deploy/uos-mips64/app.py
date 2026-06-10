#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
公文排版 Web 工具 v14 — Linux/统信UOS 适配版（四步流水线）
- 前端页面：直接 serve frontend/index.html（含参数面板 + A4 预览弹窗）
- API 接口：/api/format 上传排版、/api/download/<task_id> 下载、/api/preview/<task_id> 预览、/api/defaults 默认参数
- 支持统信UOS、Deepin、麒麟等国产 Linux 系统

启动方式：
    python3 app_linux.py
    然后浏览器打开 http://localhost:5000
"""

import os, sys, uuid, time, re, io, json

from flask import Flask, request, jsonify, send_file, send_from_directory, after_this_request
from werkzeug.utils import secure_filename
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ============================================================
#  路径配置（Linux 适配）
# ============================================================

# 脚本所在目录
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# 前端文件目录（与脚本同级的 frontend/）
FRONTEND_DIR = os.path.join(SCRIPT_DIR, 'frontend')

# 工作目录（存放 uploads 和 results）
WORK_DIR = os.path.join(SCRIPT_DIR, 'work')
UPLOAD_FOLDER = os.path.join(WORK_DIR, 'uploads')
RESULT_FOLDER = os.path.join(WORK_DIR, 'results')

# ============================================================
#  排版规范常量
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
#  辅助函数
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
#  标题识别 — 支持句号结束或换行结束
# ============================================================

def is_h1(text):
    """一级标题：一、xxx 或 一.xxx，以句号或换行结束"""
    return bool(re.match(r'^[一二三四五六七八九十]+[、．.]', text.strip()))

def is_h2(text):
    """二级标题：（一）xxx，以句号或换行结束"""
    return bool(re.match(r'^（[一二三四五六七八九十]+）', text.strip()))

def is_h3(text):
    """三级标题：1．xxx（全角句号U+FF0E），以句号或换行结束"""
    return bool(re.match(r'^\d+\uFF0E', text.strip()))

def is_h4(text):
    """四级标题：（1）xxx，以句号或换行结束"""
    return bool(re.match(r'^（\d+）', text.strip()))

def is_date_line(text):
    t = text.strip()
    return len(t) <= 15 and bool(re.match(r'^\d{4}年\d{1,2}月\d{1,2}日$', t))

def is_org_line(text):
    t = text.strip()
    return bool(re.search(r'(国资委|局|部|委|厅|处|公司|院|中心|办公室|委员会|集团)$', t))

def is_attach_note(text):
    return bool(re.match(r'^附件[：:]\d+\.', text.strip()))

def is_attach_wrap(text):
    return bool(re.match(r'^\d+\.\s*\S', text.strip()))

def is_attach_page_title(text):
    return bool(re.match(r'^附件\d+$', text.strip()))

def is_empty_line(text):
    return not text.strip()

def is_greeting_line(text):
    """判断是否为称呼行（如"各单位："、"各位领导："）"""
    t = text.strip()
    return len(t) <= 15 and (t.endswith('：') or t.endswith(':'))

def classify_single(text):
    """单段分类：按优先级匹配"""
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

def find_title_period(text):
    """找到标题中第一个句号位置（句号后还有正文时才视为标题结束）"""
    for j, ch in enumerate(text):
        if ch == '。':
            if j < len(text) - 1 and text[j+1:].strip():
                return j + 1  # 返回句号后位置（不含句号）
    return None

def split_heading_body(text):
    """对h1-h4标题，找到句号分割点，返回 (title_text, body_text)"""
    pos = find_title_period(text)
    if pos is not None:
        return text[:pos], text[pos:]
    return text, None

# ============================================================
#  四步排版流程
# ============================================================

def format_document(input_path, output_path, params=None):
    """排版主流程：清理→标题识别→正文识别→格式化"""
    if params is None:
        params = {}

    global MARGIN_TOP, MARGIN_BOTTOM, MARGIN_LEFT, MARGIN_RIGHT
    global HEADER_DIST, FOOTER_DIST, LINE_PT, LINE_TW
    global FONT_MAIN_TITLE, FONT_BODY, FONT_H1, FONT_H2, FONT_WESTERN
    global SZ_MAIN_TITLE, SZ_BODY, INDENT_2CHAR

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
        # 应用自定义参数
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

        # === 四步流水线 ===
        step1_cleanup(doc)           # 步骤1：清理空格/空白行/乱码
        step2_identify_titles(doc)   # 步骤2：识别主标题和1-4级标题
        step3_identify_body(doc)     # 步骤3：识别正文文字
        step4_apply_format(doc)      # 步骤4：按规范整体排版（含页码/页边距）

        doc.save(output_path)
        print(f'排版完成: {output_path}')

    finally:
        MARGIN_TOP, MARGIN_BOTTOM, MARGIN_LEFT, MARGIN_RIGHT = \
            _orig['MARGIN_TOP'], _orig['MARGIN_BOTTOM'], _orig['MARGIN_LEFT'], _orig['MARGIN_RIGHT']
        HEADER_DIST, FOOTER_DIST = _orig['HEADER_DIST'], _orig['FOOTER_DIST']
        LINE_PT, LINE_TW = _orig['LINE_PT'], _orig['LINE_TW']
        FONT_MAIN_TITLE, FONT_BODY, FONT_H1, FONT_H2, FONT_WESTERN = \
            _orig['FONT_MAIN_TITLE'], _orig['FONT_BODY'], _orig['FONT_H1'], _orig['FONT_H2'], _orig['FONT_WESTERN']
        SZ_MAIN_TITLE, SZ_BODY, INDENT_2CHAR = \
            _orig['SZ_MAIN_TITLE'], _orig['SZ_BODY'], _orig['INDENT_2CHAR']


# ============================================================
#  步骤1：清理空格/空白行/乱码
# ============================================================

def step1_cleanup(doc):
    """清理文档：删除多余空格、空白行、乱码字符"""
    print('  [1/4] 清理文档：空格/空白行/乱码...')
    cleaned_runs = 0
    removed_paras = 0

    for para in doc.paragraphs:
        for run in para.runs:
            t = run.text or ''
            if not t:
                continue
            orig = t

            # 1a. 删除乱码：保留中文、中文标点、全角符号、ASCII可打印字符、常用Unicode
            t = re.sub(
                r'[^\u4e00-\u9fff\u3000-\u303f\uff00-\uffef'
                r'\u0020-\u007e\u00a0\u00b7'
                r'\u2018\u2019\u201c\u201d\u2013\u2014\u2026\u00b1\u00d7\u00f7'
                r'\u2100-\u214f'        # 字母式符号 ™℠
                r'\u2190-\u21ff'        # 箭头
                r'\u2200-\u22ff'        # 数学运算
                r'\u2300-\u23ff'        # 杂项技术
                r'\u2460-\u24ff'        # 带圈数字
                r'\u2500-\u257f'        # 制表符
                r'\u2600-\u26ff'        # 杂项符号
                r'\u2700-\u27bf]+',     # 装饰符号
                '', t)

            # 1b. 中文字符间删除多余空格（CJK字符间不留空格）
            t = re.sub(r'([\u4e00-\u9fff\u3000-\u303f\uff00-\uffef])\s+([\u4e00-\u9fff\u3000-\u303f\uff00-\uffef])', r'\1\2', t)

            # 1c. 连续空格压缩为单个半角空格
            t = re.sub(r'[ \u3000]+', ' ', t)

            # 1d. 删除首尾空格
            t = t.strip()

            if t != orig:
                run.text = t
                cleaned_runs += 1

    # 1e. 删除所有无文字的空白段落
    paras = doc.paragraphs
    to_remove = []
    for i, p in enumerate(paras):
        if not p.text.strip():
            to_remove.append(i)

    for i in reversed(to_remove):
        if i < len(paras):
            el = paras[i]._element
            el.getparent().remove(el)
            removed_paras += 1

    print(f'       清理了 {cleaned_runs} 个文本片段，删除了 {removed_paras} 个空白行')


# ============================================================
#  步骤2：识别主标题和1-4级标题
# ============================================================

def step2_identify_titles(doc):
    """识别文档结构：主标题（第1-2行）+ 各级标题"""
    print('  [2/4] 标题识别...')
    paras = doc.paragraphs
    n = len(paras)
    types = [None] * n
    heading_splits = {}  # idx -> body_text (标题句号后的正文部分)

    non_empty = [(i, p) for i, p in enumerate(paras) if p.text.strip()]
    if not non_empty:
        doc._gw_types = types
        doc._gw_splits = {}
        return

    # 2a. 主标题：前1-2个非空段落
    first_idx = non_empty[0][0]
    types[first_idx] = 'main_title'
    # 第2段也可能是主标题（双行标题，如"浙江省国资委关于..." + "财务绩效评价..."）
    if len(non_empty) >= 2:
        second_idx = non_empty[1][0]
        t2 = paras[second_idx].text.strip()
        # 如果不是称呼行、不是标题编号开头，则可能是副标题
        if not is_greeting_line(t2) and not is_h1(t2) and not is_h2(t2):
            types[second_idx] = 'main_title'

    # 2b. 检测称呼行（主标题之后最先出现的"xxx："格式）
    greeting_idx = None
    for i in range(1, min(4, len(non_empty))):
        idx_c = non_empty[i][0]
        t_c = paras[idx_c].text.strip()
        if types[idx_c] is not None:
            continue
        if is_greeting_line(t_c):
            types[idx_c] = 'greeting'
            greeting_idx = idx_c
            break

    # 2c. 逐段分类：附件 > 标题 > 日期 > 落款 > 其他
    for idx, p in non_empty:
        if types[idx] is not None:
            continue
        t = p.text.strip()
        tp = classify_single(t)
        types[idx] = tp

        # 对h1-h4标题，检测句号分割点
        if tp in ('h1', 'h2', 'h3', 'h4'):
            title_part, body_part = split_heading_body(t)
            if body_part:
                heading_splits[idx] = body_part

    # 2d. 修正：正文区域内的日期行应归为正文
    for idx, p in non_empty:
        if types[idx] != 'date':
            continue
        if greeting_idx is not None and idx > greeting_idx:
            # 日期在称呼行之后，且不在文档末尾 → 可能是正文中的日期
            near_end = (idx >= len(paras) - 3)
            if not near_end:
                types[idx] = 'body'

    # 2e. 修正：附件说明后的换行项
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
    doc._gw_splits = heading_splits

    stats = {}
    for t in types:
        if t:
            stats[t] = stats.get(t, 0) + 1
    print(f'       分类完成，共 {len(non_empty)} 个非空段: {dict(stats)}')
    if heading_splits:
        print(f'       检测到 {len(heading_splits)} 个标题含正文分割')


# ============================================================
#  步骤3：识别正文文字
# ============================================================

def step3_identify_body(doc):
    """显式识别正文：非标题/非称呼/非日期/非落款/非附件 → 正文"""
    print('  [3/4] 正文识别...')
    paras = doc.paragraphs
    types = doc._gw_types
    n = len(paras)
    body_count = 0

    for i, p in enumerate(paras):
        t = p.text.strip()
        if not t:
            continue
        if types[i] is None:
            types[i] = 'body'
            body_count += 1

    print(f'       新识别正文 {body_count} 段')
    stats = {}
    for t in types:
        if t:
            stats[t] = stats.get(t, 0) + 1
    print(f'       完整分类: {dict(stats)}')


# ============================================================
#  步骤4：按规范整体排版
# ============================================================

def step4_apply_format(doc):
    """统一格式化：标题/正文/称呼/日期/落款/附件 + 页码 + 页边距"""
    print('  [4/4] 应用格式...')
    paras = doc.paragraphs
    types = doc._gw_types
    splits = doc._gw_splits
    n = len(paras)
    stats = {}

    # ---- 4a. 按类型格式化每段 ----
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

        elif tp == 'greeting':
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p)

        elif tp in ('h1', 'h2', 'h3', 'h4'):
            # 句号分割：句号前为标题字体，句号后（如有）为正文字体
            body_suffix = splits.get(i)
            if tp == 'h1':
                h_font, h_sz = FONT_H1, SZ_BODY
                align = 'left'
                indent = INDENT_2CHAR
            elif tp == 'h2':
                h_font, h_sz = FONT_H2, SZ_BODY
                align = 'both'
                indent = INDENT_2CHAR
            elif tp == 'h3':
                h_font, h_sz = FONT_BODY, SZ_BODY
                align = 'left'
                indent = INDENT_2CHAR
            else:  # h4
                h_font, h_sz = FONT_BODY, SZ_BODY
                align = 'left'
                indent = INDENT_2CHAR

            if body_suffix:
                # 标题含正文：句号前用标题字体，句号后用正文字体
                title_len = len(t) - len(body_suffix)
                rebuild_para_runs_by_period(p, t, title_len, h_font, h_sz, FONT_BODY, SZ_BODY)
            else:
                set_font(p, h_font, h_sz)

            set_alignment(p, align)
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, first_line=indent)

        elif tp == 'body':
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, first_line=INDENT_2CHAR)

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

        elif tp == 'attach_note':
            # 修正附件冒号
            new_t = re.sub(r'^(附件)[：:]\s*', r'\1：', t)
            if new_t != t:
                for r in p.runs:
                    r.text = ''
                if p.runs:
                    p.runs[0].text = new_t
                else:
                    p.add_run(new_t)
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, first_line=INDENT_2CHAR)

        elif tp == 'attach_wrap':
            set_font(p, FONT_BODY, SZ_BODY)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p, left=INDENT_LEFT_ATTACH_WRAP, hanging=INDENT_HANGING_ATTACH)

        elif tp == 'attach_page':
            set_font(p, FONT_ATTACH_PAGE, SZ_BODY, bold=False)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p)

        stats[tp] = stats.get(tp, 0) + 1

    print(f'       类型统计: {dict(stats)}')

    # ---- 4b. 处理附件页 ----
    print('       处理附件页...')
    attach_page_idxs = [i for i, t in enumerate(types) if t == 'attach_page']
    if attach_page_idxs:
        for idx in attach_page_idxs:
            p = paras[idx]
            set_font(p, FONT_ATTACH_PAGE, SZ_BODY, bold=False)
            set_alignment(p, 'left')
            make_spacing(p, LINE_TW, 0, 0)
            make_indent(p)
            # 附件页前加分页符
            if idx > 0:
                prev_p = paras[idx - 1]
                if not prev_p.runs:
                    prev_p.add_run('')
                r = prev_p.runs[-1]
                br = OxmlElement('w:br')
                br.set(qn('w:type'), 'page')
                r._r.append(br)

        # 附件页内标题格式化
        for idx in attach_page_idxs:
            after_title = False
            for j in range(idx + 1, n):
                p = paras[j]
                t = p.text.strip()
                if not t:
                    make_spacing(p, LINE_TW, 0, 0)
                    continue
                if types[j] == 'attach_page':
                    break
                if not after_title:
                    set_font(p, FONT_ATTACH_TITLE, SZ_MAIN_TITLE)
                    set_alignment(p, 'center')
                    make_spacing(p, LINE_TW, 0, 0)
                    make_indent(p)
                    after_title = True
                    continue
                set_font(p, FONT_BODY, SZ_BODY)
                set_alignment(p, 'left')
                make_spacing(p, LINE_TW, 0, 0)
                make_indent(p, first_line=INDENT_2CHAR)

    # ---- 4c. 设置页码 ----
    print('       设置页码...')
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
        print('       页码已设置')
    except Exception as e:
        print(f'       [!] 页码设置失败: {e}')

    # ---- 4d. 设置页边距 ----
    print('       设置页边距...')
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
            paragraphs.append({'text': '', 'is_empty': True})
            continue

        font_ea = '仿宋_GB2312'
        font_west = 'Times New Roman'
        size_pt = 16
        bold = False
        alignment = 'left'
        indent_first = 0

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

            ind = pPr.find(qn('w:ind'))
            if ind is not None:
                fl = ind.get(qn('w:firstLine'))
                if fl is not None:
                    indent_first = int(fl)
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

# ============================================================
#  Flask 应用配置
# ============================================================

app = Flask(__name__)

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

    params = None
    if 'params' in request.form:
        try:
            params = json.loads(request.form['params'])
        except Exception:
            pass
    elif request.is_json:
        body = request.get_json(silent=True) or {}
        params = body.get('params')

    task_id   = str(uuid.uuid4()).replace('-', '')[:16]
    safe_name = secure_filename(file.filename)
    in_path   = os.path.join(UPLOAD_FOLDER, f'{task_id}_input_{safe_name}')
    out_name  = safe_name
    out_path  = os.path.join(RESULT_FOLDER, f'{task_id}_output_{safe_name}')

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

@app.route('/api/preview/<task_id>', methods=['GET'])
def preview_doc(task_id):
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
    print("  机关公文排版工具 v14 (四步流水线)")
    print("=" * 55)
    print(f"  前端页面: http://localhost:5000")
    print(f"  排版接口: POST /api/format")
    print(f"  预览接口: GET  /api/preview/<task_id>")
    print(f"  默认参数: GET  /api/defaults")
    print(f"  工作目录: {WORK_DIR}")
    print("=" * 55)
    app.run(host='0.0.0.0', port=5000, debug=False)
