#!/usr/bin/env python3
"""验证 v3 排版结果"""
import sys, re
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

def twips_to_cm(t):
    return t * 2.54 / 1440

def get_margins(doc):
    try:
        body = doc.element.body
        sp = body.find(qn('w:sectPr'))
        pg = sp.find(qn('w:pgMar')) if sp is not None else None
        if pg is None:
            return {}
        return {
            'top': twips_to_cm(int(pg.get(qn('w:top') or 0))),
            'bottom': twips_to_cm(int(pg.get(qn('w:bottom') or 0))),
            'left': twips_to_cm(int(pg.get(qn('w:left') or 0))),
            'right': twips_to_cm(int(pg.get(qn('w:right') or 0))),
            'header': twips_to_cm(int(pg.get(qn('w:header') or 0))),
            'footer': twips_to_cm(int(pg.get(qn('w:footer') or 0))),
        }
    except Exception as e:
        print('margin err:', e)
        return {}

def get_line_pt(para):
    try:
        pPr = para._p.pPr
        if pPr is None: return None
        sp = pPr.find(qn('w:spacing'))
        if sp is None: return None
        v = sp.get(qn('w:line'))
        return int(v) / 20 if v else None
    except: return None

def get_ba_pt(para):
    try:
        pPr = para._p.pPr
        if pPr is None: return 0, 0
        sp = pPr.find(qn('w:spacing'))
        if sp is None: return 0, 0
        b = sp.get(qn('w:before')) or '0'
        a = sp.get(qn('w:after')) or '0'
        return int(b)/20, int(a)/20
    except: return 0, 0

def main():
    path = sys.argv[1] if len(sys.argv)>1 else r"C:/Users/姜少波/Downloads/测试文档_排版后_v3.docx"
    doc = Document(path)
    print(f"验证文件: {path}")
    print("=" * 60)
    errors = []

    # 1. 页边距
    m = get_margins(doc)
    t = m.get('top', 0); b = m.get('bottom', 0); l = m.get('left', 0); r = m.get('right', 0)
    h = m.get('header', 0); f = m.get('footer', 0)
    ok_t = abs(t-3.4)<0.06; ok_b=abs(b-3.0)<0.06; ok_lr=abs(l-2.7)<0.06 and abs(r-2.7)<0.06
    ok_h=abs(h-1.5)<0.06; ok_f=abs(f-2.2)<0.06
    print(f"页边距: 上={t:.3f}cm 下={b:.3f}cm 左={l:.3f}cm 右={r:.3f}cm")
    print(f"  {'✅' if ok_t else '❌'}上 {'✅' if ok_b else '❌'}下 {'✅' if ok_lr else '❌'}左右")
    print(f"页眉距={h:.3f}cm 页脚距={f:.3f}cm  {'✅' if ok_h and ok_f else '❌'}页眉页脚")

    # 2. 段落
    print("\n段落格式检查:")
    for i, p in enumerate(doc.paragraphs):
        txt = p.text.strip()
        if not txt: continue
        align = p.paragraph_format.alignment
        ls = get_line_pt(p)
        bf, af = get_ba_pt(p)

        is_org = bool(re.search(r'(国资委|局|部|委|厅|处|公司|院|中心|办公室|委员会)$', txt))
        is_date = bool(re.search(r'\d{4}年\d{1,2}月\d{1,2}日', txt))
        is_h1 = re.match(r'^[一二三四五六七八九十]+、', txt)
        is_h2 = re.match(r'^（[一二三四五六七八九十]+）', txt)
        is_h3 = re.match(r'^\d+．', txt)
        is_h4 = re.match(r'^（\d+）', txt)

        tag = '[?]'; exp_bf = 0
        if is_org: tag='[单位]'; exp_bf=60
        elif is_date: tag='[日期]'
        elif is_h1: tag='[H1]'
        elif is_h2: tag='[H2]'
        elif is_h3: tag='[H3]'
        elif is_h4: tag='[H4]'
        elif i<=2: tag='[标题]'
        else: tag='[正文]'

        if ls and abs(ls-30)>1:
            errors.append(f"  [{i}]{tag} 行距={ls:.0f}pt(应30) | {txt[:18]}")
        if abs(bf - exp_bf) > 2:
            errors.append(f"  [{i}]{tag} 段前={bf:.0f}pt(应{exp_bf}) | {txt[:18]}")

        al = (align.name[:4] if align is not None else '?')
        print(f"  {tag}[{i}] al={al} 行距={ls}pt 段前={bf}pt | {txt[:24]}")

    # 3. 页码
    print("\n页码检查:")
    try:
        footer = doc.sections[0].footer
        for p in footer.paragraphs:
            t = p.text.strip()
            if t: print(f"  页脚: {repr(t)} 对齐={p.paragraph_format.alignment}")
    except: print("  (无页脚)")

    print("\n" + "=" * 60)
    if errors:
        print(f"发现问题: {len(errors)} 个")
        for e in errors: print(e)
    else:
        print("✅ 所有检查通过！")

if __name__ == '__main__':
    main()
