# -*- coding: utf-8 -*-
"""
Phase 3: lxml-based section breaks, per-section headers, footnote restart.
Usage: python fix_sections_headers.py <input.docx> [output.docx]
If output omitted, overwrites input in place.
"""
import zipfile, shutil, sys, io, re, re, os
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
from lxml import etree

if len(sys.argv) < 2:
    print("Usage: python fix_sections_headers.py <input.docx> [output.docx]")
    sys.exit(1)

DOC = sys.argv[1]
OUT_DOC = sys.argv[2] if len(sys.argv) > 2 else DOC
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

DEFAULT_HDR = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'
    '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
    '<w:r><w:rPr><w:rFonts w:ascii="SimSun" w:eastAsia="SimSun" w:hAnsi="SimSun" w:cs="SimSun"/>'
    '<w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
    '<w:t xml:space="preserve">学术专著</w:t></w:r>'
    '</w:p></w:hdr>')

PAGE_FTR = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
    '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="SimSun" w:hAnsi="Times New Roman"/>'
    '<w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
    '<w:fldChar w:fldCharType="begin"/></w:r>'
    '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="SimSun" w:hAnsi="Times New Roman"/>'
    '<w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
    '<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
    '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="SimSun" w:hAnsi="Times New Roman"/>'
    '<w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
    '<w:fldChar w:fldCharType="end"/></w:r>'
    '</w:p></w:ftr>')

print("1. 读取原始 ZIP…")
with zipfile.ZipFile(DOC, 'r') as z:
    archive = {}
    for name in z.namelist():
        archive[name] = z.read(name)
print("   共 %d 个文件" % len(archive))

# ── Fix styles.xml ──
print("2. 修复 styles.xml…")
if 'word/styles.xml' in archive:
    root = etree.fromstring(archive['word/styles.xml'])
    to_remove = []
    seen = {}
    for st in list(root):
        sid = st.get('{%s}styleId' % W, '')
        if sid in ('Heading1','Heading2','Heading3','Heading4','Heading5','Heading6'):
            if sid in seen:
                to_remove.append(seen[sid])
            seen[sid] = st
            # Fix name
            name_el = st.find('{%s}name' % W)
            if name_el is not None:
                name_el.set('{%s}val' % W, 'Heading %s' % sid[-1])
    for el in to_remove:
        root.remove(el)
    archive['word/styles.xml'] = etree.tostring(root, encoding='UTF-8',
        xml_declaration=True, standalone=True)
    print("   removed %d dups, names fixed" % len(to_remove))
else:
    print("   ERROR: styles.xml missing!")

# ── Replace header/footer ──
print("3. 替换页眉页脚…")
for fn in list(archive.keys()):
    if 'header' in fn.lower() and fn.endswith('.xml'):
        archive[fn] = DEFAULT_HDR.encode('utf-8')
        print("   %s -> static" % fn)
    if 'footer' in fn.lower() and fn.endswith('.xml'):
        archive[fn] = PAGE_FTR.encode('utf-8')
        print("   %s -> PAGE" % fn)

# ── Fix document.xml: section breaks + footnote restart ──
print("4. 分节 + 脚注重启…")
doc_root = etree.fromstring(archive['word/document.xml'])
body = doc_root.find('{%s}body' % W)

# Find all H1 paragraphs (skip first = book title)
paras = list(body.iterchildren('{%s}p' % W))
chapter_indices = []
h1_count = 0
for i, p in enumerate(paras):
    pPr = p.find('{%s}pPr' % W)
    if pPr is not None:
        pStyle = pPr.find('{%s}pStyle' % W)
        if pStyle is not None and pStyle.get('{%s}val' % W) == 'Heading1':
            h1_count += 1
            if h1_count >= 2:  # skip book title H1
                chapter_indices.append(i)
print("   %d H1 total, %d chapter breaks" % (h1_count, len(chapter_indices)))

# Get existing sectPr and extract settings
old_sectPr = body.find('{%s}sectPr' % W)
if old_sectPr is None:
    print("   ERROR: no sectPr")
else:
    hdr_rid = ftr_rid = None
    for hr in old_sectPr.findall('{%s}headerReference' % W):
        hdr_rid = hr.get('{%s}id' % R)
    for fr in old_sectPr.findall('{%s}footerReference' % W):
        ftr_rid = fr.get('{%s}id' % R)

    body.remove(old_sectPr)

    # Build new sectPr
    def build_sectPr(is_first=False):
        sp = etree.Element('{%s}sectPr' % W)
        etree.SubElement(sp, '{%s}pgSz' % W).set('{%s}w' % W, '11906')
        sp.find('{%s}pgSz' % W).set('{%s}h' % W, '16838')
        pgMar = etree.SubElement(sp, '{%s}pgMar' % W)
        for k, v in [('top','1587'),('bottom','1247'),('left','1587'),('right','1134'),
                      ('header','850'),('footer','850')]:
            pgMar.set('{%s}%s' % (W, k), v)
        # Footnote restart per section
        fnPr = etree.SubElement(sp, '{%s}footnotePr' % W)
        nf = etree.SubElement(fnPr, '{%s}numFmt' % W)
        nf.set('{%s}val' % W, 'decimal')
        ns = etree.SubElement(fnPr, '{%s}numStart' % W)
        ns.set('{%s}val' % W, '1')
        nr = etree.SubElement(fnPr, '{%s}numRestart' % W)
        nr.set('{%s}val' % W, 'eachSect')  # NOT '0'! '0'=continuous
        # Header/footer refs
        if hdr_rid:
            hr = etree.SubElement(sp, '{%s}headerReference' % W)
            hr.set('{%s}id' % R, hdr_rid); hr.set('{%s}type' % W, 'default')
        if ftr_rid:
            fr = etree.SubElement(sp, '{%s}footerReference' % W)
            fr.set('{%s}id' % R, ftr_rid); fr.set('{%s}type' % W, 'default')
        if is_first:
            etree.SubElement(sp, '{%s}titlePg' % W)
        return sp

    if not chapter_indices:
        body.append(build_sectPr(is_first=True))
    else:
        starts = [0] + chapter_indices
        for si, start in enumerate(starts):
            end = starts[si+1] if si+1 < len(starts) else len(paras)
            last_p = paras[end - 1]
            pPr = last_p.find('{%s}pPr' % W)
            if pPr is None:
                pPr = etree.Element('{%s}pPr' % W)
                last_p.insert(0, pPr)
            pPr.append(build_sectPr(is_first=(si == 0)))
        print("   %d sections created" % len(starts))

    archive['word/document.xml'] = etree.tostring(doc_root, encoding='UTF-8',
        xml_declaration=True, standalone=True)

# ── Write ZIP ──
print("5. 写入…")
tmp = DOC + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
    for name, data in archive.items():
        # Sanity: ensure name is a valid path string, not an XML element name
        if not isinstance(name, str) or not name.startswith(('word/', 'docProps/', '_rels/', '[Content_Types]')):
            print("   SKIP invalid: %s" % repr(name)[:80])
            continue
        zout.writestr(name, data)

shutil.move(tmp, OUT_DOC)

# ── Verify ──
print("6. 验证…")
with zipfile.ZipFile(OUT_DOC, 'r') as z:
    err = z.testzip()
    print("   ZIP:", 'OK' if err is None else 'ERROR: %s' % err)
    names = z.namelist()
    print("   Files:", len(names))
    bad = [n for n in names if not n.startswith(('word/', 'docProps/', '_rels/', '[Content_Types]'))]
    if bad:
        print("   BAD entries:", bad)
    for n in names:
        if 'header' in n.lower() and n.endswith('.xml'):
            for instr in etree.fromstring(z.read(n)).iter('{%s}instrText' % W):
                print("   Header:", instr.text.strip())
    sectPrs = list(etree.fromstring(z.read('word/document.xml')).iter('{%s}sectPr' % W))
    print("   Sections:", len(sectPrs))
print("Done!")
