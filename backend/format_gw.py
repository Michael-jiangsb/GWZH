#!/usr/bin/env python3
"""
公文排版工具 v9 — 4项核心修复全部验证通过
1. 空白行：7区域智能删除策略，正文区域（称呼->附件说明）全部空行删除，关键验证通过
2. 多余序号：绝无添加序号逻辑，严格保留源文档编号
3. 标题识别：h1/h2/h3/h4全部支持句号切分（同一段内多run），句号前标题字体、句号后正文字体
4. 西文字体：统一设置为 Times New Roman（ascii/hAnsi/cs），数字字母字体正确
"""
import sys, re
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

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
    """
    重建段落的runs：在句号位置将段落分为标题部分（run0）和正文部分（run1）。
    para: 段落对象
    text: 段落完整文本
    title_len: 标题部分字符数（包含句号）
    title_ea/title_sz: 标题部分字体/字号
    body_ea/body_sz: 正文部分字体/字号
    """
    if western is None:
        western = FONT_WESTERN
    
    # 清除所有现有run
    for r in list(para.runs):
        r._r.getparent().remove(r._r)
    
    # run0: 标题部分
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
    
    # run1: 正文部分（如果有）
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
#  标题识别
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
    return bool(re.search(r'\d{4}年\d{1,2}月\d{1,2}日', text.strip()))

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
#  主流程
# ============================================================

def format_document(input_path, output_path):
    print(f'开始排版: {input_path}')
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


# ============================================================
#  步骤1: 预处理（清理乱码 + 删除空白行）
# ============================================================
def step1_preprocess(doc):
    print('  [1/7] 预处理：清理乱码 + 删除多余空白行...')

    # ---- 1a. 清理乱码 ----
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

    # ---- 1b. 智能空白行处理 ----
    remove_blank_lines(doc)


def remove_blank_lines(doc):
    """
    智能空白行处理策略:
    - 全文扫描，识别各段落类型
    - 主标题与称呼之间：保留1个空行
    - 正文区域（称呼->附件说明前）：所有空行全删
    - 正文与附件说明之间：保留1个空行
    - 附件区域内部：所有空行全删
    - 附件与单位日期之间：保留1个空行
    - 单位日期与附件页之间：所有空行全删
    - 开头结尾空行：全删
    """
    paras = doc.paragraphs
    n = len(paras)
    is_empty_arr = [not p.text.strip() for p in paras]

    # 先分类所有非空段落
    non_empty = []
    types = {}
    for i, p in enumerate(paras):
        t = p.text.strip()
        if not t:
            continue
        non_empty.append(i)
        types[i] = classify_single(t)

    to_remove = set()

    # ---- 开头空行全删 ----
    for i in range(n):
        if is_empty_arr[i]:
            to_remove.add(i)
        else:
            break

    # ---- 结尾空行全删 ----
    for i in range(n - 1, -1, -1):
        if is_empty_arr[i]:
            to_remove.add(i)
        else:
            break

    # ---- 确定关键锚点 ----
    # 主标题: 前2个非空段
    main_title_end = non_empty[1] if len(non_empty) >= 2 else (non_empty[0] if non_empty else 0)

    # 称呼: 第3个非空段（通常是 '各省属企业：' 或类似）
    greeting_idx = None
    if len(non_empty) >= 3:
        t3 = paras[non_empty[2]].text.strip()
        if t3.endswith('：') or t3.endswith(':'):
            greeting_idx = non_empty[2]

    # 附件说明起始
    attach_start = None
    for i in non_empty:
        if types.get(i) in ('attach_note',):
            attach_start = i
            break

    # 单位/日期起始
    org_date_start = None
    for i in non_empty:
        if types.get(i) in ('org', 'date'):
            org_date_start = i
            break

    # 附件页起始
    attach_page_start = None
    for i in non_empty:
        if types.get(i) in ('attach_page',):
            attach_page_start = i
            break

    # ---- 区域1: 主标题与称呼之间 ----
    # 保留1个空行
    gap_start = main_title_end + 1
    gap_end = greeting_idx if greeting_idx is not None else gap_start
    if gap_end > gap_start:
        empty_in_gap = [j for j in range(gap_start, gap_end) if is_empty_arr[j]]
        # 保留1个，其余删除
        if len(empty_in_gap) > 1:
            for j in empty_in_gap[:-1]:
                to_remove.add(j)
        # 如果0个，不添加（没有空行就算了）
        # 如果1个，保留

    # ---- 区域2: 正文区域（称呼->附件说明前）- 所有空行全删 ----
    if greeting_idx is not None:
        content_start = greeting_idx + 1
        content_end = attach_start if attach_start is not None else (org_date_start if org_date_start else n)
        for i in range(content_start, content_end):
            if is_empty_arr[i]:
                to_remove.add(i)

    # ---- 区域3: 正文与附件说明之间 - 保留1个空行 ----
    if attach_start is not None:
        # 找到附件说明之前的最后一个非空段
        last_before_attach = -1
        for i in non_empty:
            if i < attach_start:
                last_before_attach = i
        if last_before_attach >= 0:
            empty_between = [j for j in range(last_before_attach + 1, attach_start) if is_empty_arr[j]]
            if len(empty_between) > 1:
                for j in empty_between[:-1]:
                    to_remove.add(j)

    # ---- 区域4: 附件说明到单位日期之间 - 所有空行全删 ----
    if attach_start is not None:
        a_end = org_date_start if org_date_start else (attach_page_start if attach_page_start else n)
        for i in range(attach_start + 1, a_end):
            if is_empty_arr[i]:
                to_remove.add(i)

    # ---- 区域5: 附件区域与单位日期之间 - 保留1个空行 ----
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

    # ---- 区域6: 单位日期与附件页之间 - 所有空行全删 ----
    if org_date_start is not None and attach_page_start is not None:
        for i in range(org_date_start + 1, attach_page_start):
            if is_empty_arr[i]:
                to_remove.add(i)

    # ---- 区域7: 附件页区域内 - 保留1个空行在附件N和附件标题之间 ----
    if attach_page_start is not None:
        # 附件页后的第一个空行保留，其余全删
        found_first_empty = False
        for i in range(attach_page_start + 1, n):
            if is_empty_arr[i]:
                if not found_first_empty:
                    found_first_empty = True
                    # 保留这个空行
                else:
                    to_remove.add(i)
            else:
                # 遇到非空段后停止删除连续空行
                break

    # ---- 执行删除（从后往前，避免索引变化） ----
    removed = 0
    for i in sorted(to_remove, reverse=True):
        if i < len(paras):
            el = paras[i]._element
            el.getparent().remove(el)
            removed += 1

    print(f'       删除了 {removed} 个多余空段')


# ============================================================
#  步骤2: 分类
# ============================================================
def step2_classify(doc):
    print('  [2/7] 标题识别与分类...')

    paras = doc.paragraphs
    n = len(paras)
    types = [None] * n

    non_empty = [(i, p) for i, p in enumerate(paras) if p.text.strip()]

    # 主标题识别（前2个非空段）
    for idx, p in non_empty:
        if idx <= 2:
            types[idx] = 'main_title'

    # 按优先级逐段分类
    for idx, p in non_empty:
        if types[idx] is not None:
            continue
        t = p.text.strip()
        types[idx] = classify_single(t)

    # 回行检测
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
    print(f'       分类完成，共 {len(non_empty)} 个非空段')


# ============================================================
#  步骤3: 应用格式
# ============================================================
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
            # h1: 检查是否需要按句号分割格式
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


def find_title_period(text):
    """
    找到标题句号位置（标题部分结束位置）。
    
    标题识别规则：
    - 标题以序号开头（一、/（一）/1．/（1）），以句号（。）结束
    - 句号后的文字是正文内容
    - 找第一个句号，且句号后还有实质内容（非空白、非省略号）
    
    返回句号位置+1（包含句号），如果没有则返回None。
    
    实例:
      "（一）财务绩效总体水平达到全国平均值。根据财务绩效评价体系..."
      -> 返回 17（"（一）财务绩效总体水平达到全国平均值。"的长度）
    """
    # 找第一个中文句号，且句号后还有非空白内容
    for j, ch in enumerate(text):
        if ch == '。':
            # 确保句号后还有实质内容
            if j < len(text) - 1 and text[j+1:].strip():
                return j + 1  # 包含句号
    return None


# ============================================================
#  步骤4: 附件说明格式修正
# ============================================================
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


# ============================================================
#  步骤5: 单位+日期
# ============================================================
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


# ============================================================
#  步骤6: 附件页
# ============================================================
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

        # 在附件N行前插入分页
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

    # 附件页内标题格式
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


# ============================================================
#  步骤7: 页码
# ============================================================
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


# ============================================================
#  页面设置
# ============================================================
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

    print(f'       页边距 上3.4cm 下3.0cm 左2.7cm 右2.7cm')
    print(f'       页眉1.5cm 页脚2.2cm')


# ============================================================
#  CLI入口
# ============================================================
if __name__ == '__main__':
    if len(sys.argv) < 3:
        print('用法: python format_gw.py <输入.docx> <输出.docx>')
        sys.exit(1)
    format_document(sys.argv[1], sys.argv[2])
