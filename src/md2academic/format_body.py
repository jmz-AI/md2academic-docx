# -*- coding: utf-8 -*-
"""
V3 Final: 纯 python-docx 学术排版。无 ZIP 操作，无 ElementTree 序列化。
"""
"""
Phase 2: python-docx body formatting.
Usage: python format_body.py <input.docx> [output.docx]
If output omitted, overwrites input in place.
"""
import os, sys, shutil, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

if len(sys.argv) < 2:
    print("Usage: python format_body.py <input.docx> [output.docx]")
    sys.exit(1)

SRC = sys.argv[1]
OUT = sys.argv[2] if len(sys.argv) > 2 else SRC
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

print("=" * 60)
print("学术排版 · python-docx 格式化")
print("=" * 60)
print("输入: %s" % SRC)

if SRC != OUT:
    shutil.copy2(SRC, OUT)
doc = Document(OUT)

def el(tag):
    return OxmlElement(tag)

def set_or_replace(parent, tag, attribs):
    """删除父元素下所有同名tag并创建新的"""
    for old in parent.findall(qn(tag)):
        parent.remove(old)
    new_el = el(tag)
    for k, v in attribs.items():
        new_el.set(qn(k), str(v))
    parent.append(new_el)
    return new_el

def ensure(parent, tag):
    """确保子元素存在"""
    child = parent.find(qn(tag))
    if child is None:
        child = el(tag)
        parent.append(child)
    return child

# ═══════════════════════════════════════════════ 1. 清理重复样式 ═══
print("\n1. 清理重复样式…")
seen = {}; removed = 0
for st in list(doc.styles.element):
    sid = st.get(qn('w:styleId'))
    if sid and sid.startswith('Heading') and sid[-1].isdigit():
        if sid in seen:
            doc.styles.element.remove(seen[sid])
            removed += 1
        seen[sid] = st
print(f"  ✅ 删除 {removed} 个重复")

# ═══════════════════════════════════════════════ 2. 页面设置 ═══
print("\n2. 页面设置…")
for sec in doc.sections:
    sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.8); sec.bottom_margin = Cm(2.2)
    sec.left_margin = Cm(2.8); sec.right_margin = Cm(2.0)
    sec.header_distance = Cm(1.5); sec.footer_distance = Cm(1.5)
    sp = sec._sectPr
    if sp.find(qn('w:titlePg')) is None:
        sp.append(el('w:titlePg'))
    for eo in sp.findall(qn('w:evenAndOddHeaders')):
        sp.remove(eo)
print("  ✅ A4, T2.8/B2.2/L2.8/R2.0, titlePg")

# ═══════════════════════════════════════════════ 3. docDefaults ═══
print("\n3. docDefaults…")
se = doc.styles.element
dd = ensure(se, 'w:docDefaults')

rPrD = ensure(dd, 'w:rPrDefault')
rPr = ensure(rPrD, 'w:rPr')
set_or_replace(rPr, 'w:rFonts', {
    'w:ascii':'SimSun','w:eastAsia':'SimSun','w:hAnsi':'SimSun','w:cs':'SimSun'})
set_or_replace(rPr, 'w:sz', {'w:val':'24'})

pPrD = ensure(dd, 'w:pPrDefault')
pPr = ensure(pPrD, 'w:pPr')
set_or_replace(pPr, 'w:spacing',
    {'w:line':'360','w:lineRule':'auto','w:before':'0','w:after':'0'})
set_or_replace(pPr, 'w:ind', {'w:firstLineChars':'200'})
set_or_replace(pPr, 'w:jc', {'w:val':'both'})
print("  ✅ SimSun 12pt, 1.5x, 缩进2字, justified")

# ═══════════════════════════════════════════════ 4. 所有样式 ═══
print("\n4. 标题/正文/引文/脚注样式…")

# 4a. Normal (pandoc 输出通常没有，需显式创建)
try:
    ns = doc.styles['Normal']
except KeyError:
    ns = doc.styles.add_style('Normal', 1)  # 1 = WD_STYLE_TYPE.PARAGRAPH
ns.font.name = 'SimSun'; ns.font.size = Pt(12)
ns.paragraph_format.line_spacing = 1.5
ns.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
ns.paragraph_format.first_line_indent = Cm(0.74)
ns.paragraph_format.space_before = Pt(0)
ns.paragraph_format.space_after = Pt(0)
rPr = ensure(ns.element, 'w:rPr')
set_or_replace(rPr, 'w:rFonts', {'w:ascii':'SimSun','w:eastAsia':'SimSun',
    'w:hAnsi':'SimSun','w:cs':'SimSun'})
set_or_replace(rPr, 'w:sz', {'w:val':'24'})
pPr = ensure(ns.element, 'w:pPr')
set_or_replace(pPr, 'w:spacing', {'w:line':'360','w:lineRule':'auto',
    'w:before':'0','w:after':'0'})
set_or_replace(pPr, 'w:ind', {'w:firstLineChars':'200'})
set_or_replace(pPr, 'w:jc', {'w:val':'both'})
print("  ✅ Normal: SimSun 12pt")

# 4b. Headings (create if missing)
for sn, font, sz_half, before, after, align in [
    ('Heading 1', 'SimHei', 30, 1440, 720, 'center'),
    ('Heading 2', 'SimHei', 28, 480, 240, 'left'),
    ('Heading 3', 'SimHei', 24, 240, 120, 'left'),
    ('Heading 4', 'SimHei', 24, 120, 60, 'left'),
    ('Heading 5', 'SimHei', 24, 120, 60, 'left'),
    ('Heading 6', 'SimHei', 24, 120, 60, 'left'),
]:
    try:
        s = doc.styles[sn]
    except KeyError:
        s = doc.styles.add_style(sn, 1)
    s.font.name = font; s.font.size = Pt(sz_half / 2); s.font.bold = True
    s.paragraph_format.line_spacing = 1.5
    s.paragraph_format.space_before = Pt(before / 20)
    s.paragraph_format.space_after = Pt(after / 20)
    s.paragraph_format.first_line_indent = Cm(0)
    if align == 'center':
        s.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        s.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    rPr = ensure(s.element, 'w:rPr')
    set_or_replace(rPr, 'w:rFonts', {'w:ascii':font,'w:eastAsia':font,
        'w:hAnsi':font,'w:cs':font})
    set_or_replace(rPr, 'w:sz', {'w:val':str(sz_half)})
    set_or_replace(rPr, 'w:b', {})

    pPr = ensure(s.element, 'w:pPr')
    set_or_replace(pPr, 'w:spacing', {'w:line':'360','w:lineRule':'auto',
        'w:before':str(before),'w:after':str(after)})
    for ind_el in pPr.findall(qn('w:ind')):
        pPr.remove(ind_el)
    set_or_replace(pPr, 'w:jc', {'w:val':align})

    # 修正样式名为标准大小写（pandoc 输出是小写 "Heading 1"）
    for name_el in s.element.findall(qn('w:name')):
        name_el.set(qn('w:val'), 'Heading %s' % sn[-1])  # 确保 "Heading 1" 单空格
    # outlineLvl
    ol_val = str(int(sn[-1]) - 1)
    set_or_replace(pPr, 'w:outlineLvl', {'w:val':ol_val})

    if sn == 'Heading 1':
        pPr.insert(0, el('w:pageBreakBefore'))

    print(f"  ✅ {sn}: {font} {sz_half/2:.0f}pt outlineLvl={ol_val} {'pageBreak' if sn=='Heading 1' else ''}")

# 4c. Block Text
try:
    bt = doc.styles['Block Text']
except KeyError:
    bt = doc.styles.add_style('Block Text', 1)
bt.font.name = 'KaiTi'; bt.font.size = Pt(10.5)
bt.paragraph_format.line_spacing = 1.25
bt.paragraph_format.space_before = Pt(6); bt.paragraph_format.space_after = Pt(6)
rPr = ensure(bt.element, 'w:rPr')
set_or_replace(rPr, 'w:rFonts', {'w:ascii':'KaiTi','w:eastAsia':'KaiTi',
    'w:hAnsi':'KaiTi','w:cs':'KaiTi'})
set_or_replace(rPr, 'w:sz', {'w:val':'21'})
pPr = ensure(bt.element, 'w:pPr')
set_or_replace(pPr, 'w:spacing', {'w:line':'300','w:lineRule':'auto',
    'w:before':'120','w:after':'120'})
set_or_replace(pPr, 'w:ind', {'w:leftChars':'200','w:rightChars':'200',
    'w:firstLineChars':'200'})
set_or_replace(pPr, 'w:jc', {'w:val':'both'})
print("  ✅ Block Text: KaiTi 10.5pt")

# 4d. Footnote Text
try:
    fnt = doc.styles['Footnote Text']
except KeyError:
    fnt = doc.styles.add_style('Footnote Text', 1)
fnt.font.name = 'SimSun'; fnt.font.size = Pt(9)
fnt.paragraph_format.line_spacing = 1.0
fnt.paragraph_format.space_before = Pt(0); fnt.paragraph_format.space_after = Pt(0)
rPr = ensure(fnt.element, 'w:rPr')
set_or_replace(rPr, 'w:rFonts', {'w:ascii':'SimSun','w:eastAsia':'SimSun',
    'w:hAnsi':'SimSun','w:cs':'SimSun'})
set_or_replace(rPr, 'w:sz', {'w:val':'18'})
pPr = ensure(fnt.element, 'w:pPr')
set_or_replace(pPr, 'w:spacing', {'w:line':'240','w:lineRule':'auto',
    'w:before':'0','w:after':'0'})
print("  ✅ Footnote Text: SimSun 9pt")

# ═══════════════════════════════════════════════ 5. 书名页 ═══
print("\n5. 书名页…")
# 直接取前几个段落（pandoc 固定顺序: H1书名 → H3副题 → BlockText简介）
paras = list(doc.paragraphs)
title_h1 = paras[0]
sub_h3 = paras[1]
bt_paras = [p for p in paras[2:5] if p.style and 'block text' in (p.style.name or '').lower()]

# 书名
for run in title_h1.runs:
    run.font.name = 'SimHei'; run.font.size = Pt(22)
    run.font.bold = True; run.font.color.rgb = RGBColor(0,0,0)
pPr = ensure(title_h1._element, 'w:pPr')
set_or_replace(pPr, 'w:spacing', {'w:before':'3600','w:after':'480',
    'w:line':'360','w:lineRule':'auto'})
set_or_replace(pPr, 'w:jc', {'w:val':'center'})
print("  ✅ 书名: SimHei 22pt")

# 副题
for run in sub_h3.runs:
    run.font.name = 'SimHei'; run.font.size = Pt(16)
    run.font.color.rgb = RGBColor(0,0,0)
set_or_replace(ensure(sub_h3._element,'w:pPr'), 'w:jc', {'w:val':'center'})
print("  ✅ 副题: SimHei 16pt")

# 简介
for bt in bt_paras:
    for run in bt.runs:
        run.font.name = 'KaiTi'; run.font.size = Pt(10.5)
    pPr = ensure(bt._element, 'w:pPr')
    set_or_replace(pPr, 'w:spacing', {'w:line':'300','w:lineRule':'auto'})
    set_or_replace(pPr, 'w:ind', {'w:leftChars':'200','w:rightChars':'200'})
print("  ✅ 简介: KaiTi 10.5pt")

# ═══════════════════════════════════════════════ 6. 参考文献 ═══
print("\n6. 参考文献…")
in_bib = False; bib = 0
for p in doc.paragraphs:
    sn = (p.style.name if p.style else '').lower()
    if sn == 'heading 1' and '参考' in p.text:
        in_bib = True; continue
    if in_bib and sn == 'heading 1' and '参考' not in p.text:
        in_bib = False
    if in_bib and p.text.strip():
        pPr = ensure(p._element, 'w:pPr')
        set_or_replace(pPr, 'w:spacing', {'w:line':'240','w:lineRule':'auto',
            'w:before':'0','w:after':'0'})
        set_or_replace(pPr, 'w:ind', {'w:leftChars':'200','w:hangingChars':'200'})
        for run in p.runs:
            run.font.size = Pt(10.5)
        bib += 1
print(f"  ✅ {bib} 段 悬挂缩进")

# ═══════════════════════════════════════════════ 7. 页眉页脚 ═══
print("\n7. 页眉页脚…")
sec = doc.sections[0]

# 页眉
hdr = sec.header
hdr.is_linked_to_previous = False
for hp in hdr.paragraphs:
    hp.clear()
hp0 = hdr.paragraphs[0]
hp0.alignment = WD_ALIGN_PARAGRAPH.CENTER

for (tag, attrs, text) in [
    ('w:fldChar', {'w:fldCharType':'begin'}, None),
    ('w:instrText', {'xml:space':'preserve'}, ' STYLEREF "Heading 1" '),
    ('w:fldChar', {'w:fldCharType':'end'}, None),
]:
    r = hp0.add_run()
    r.font.name = 'SimSun'; r.font.size = Pt(9)
    e = el(tag)
    for k, v in attrs.items():
        e.set(qn(k), v)
    if text:
        e.text = text
    r._element.append(e)
print("  ✅ 页眉: STYLEREF")

# 页脚
ftr = sec.footer
ftr.is_linked_to_previous = False
for fp in ftr.paragraphs:
    fp.clear()
fp0 = ftr.paragraphs[0]
fp0.alignment = WD_ALIGN_PARAGRAPH.CENTER

for (tag, attrs, text) in [
    ('w:fldChar', {'w:fldCharType':'begin'}, None),
    ('w:instrText', {'xml:space':'preserve'}, ' PAGE '),
    ('w:fldChar', {'w:fldCharType':'end'}, None),
]:
    r = fp0.add_run()
    r.font.name = 'Times New Roman'; r.font.size = Pt(9)
    e = el(tag)
    for k, v in attrs.items():
        e.set(qn(k), v)
    if text:
        e.text = text
    r._element.append(e)
print("  ✅ 页脚: PAGE")

# ═══════════════════════════════════════════════ 8. sectPr 引用确认 ═══
print("\n8. sectPr…")
sp = sec._sectPr
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
# python-docx 设置 header/footer 后通常会自动添加引用，检查一下
has_hr = any(c.tag == qn('w:headerReference') for c in sp)
has_fr = any(c.tag == qn('w:footerReference') for c in sp)
if not has_hr:
    # 手动添加 — 需要找到正确的 rId
    for rel_id, rel in doc.part.rels.items():
        if 'header' in rel.reltype:
            hr = el('w:headerReference')
            hr.set(qn('r:id'), rel_id); hr.set(qn('w:type'), 'default')
            sp.append(hr); has_hr = True; break
if not has_fr:
    for rel_id, rel in doc.part.rels.items():
        if 'footer' in rel.reltype:
            fr = el('w:footerReference')
            fr.set(qn('r:id'), rel_id); fr.set(qn('w:type'), 'default')
            sp.append(fr); has_fr = True; break
print(f"  {'✅' if has_hr else '❌'} headerRef  {'✅' if has_fr else '❌'} footerRef")

# ═══════════════════════════════════════════════ 保存 ═══
print(f"\n{'='*60}")
doc.save(OUT)
print(f"💾 已保存: {os.path.getsize(OUT):,} bytes")
print(f"📌 用 Word 365 打开 → Ctrl+A → F9 更新域")
print(f"{'='*60}")
