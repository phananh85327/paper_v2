#!/usr/bin/env python
"""Compare two Word files element by element: paragraph styles and properties, text with its
bold, italic, superscript, subscript and size, table cells, and the exact markup of figures
and equations. Used to check that build_docx.py reproduces the teacher's file from
src/paper_vi.txt.

    python icisn2027/tools/compare_docx.py icisn2027/template/teacher_vi.docx icisn2027/build/roundtrip_vi.docx
Exit status 1 if any element differs.
"""
import sys, zipfile
from lxml import etree
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'; M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
NS = {'w': W, 'm': M}
q = lambda t: '{%s}%s' % (W, t)
def runs(p):
    out = []
    for r in p.iter(q('r')):
        rpr = r.find('w:rPr', NS)
        f = lambda tag: rpr is not None and rpr.find('w:' + tag, NS) is not None and rpr.find('w:' + tag, NS).get(q('val')) not in ('0', 'false')
        va = rpr.find('w:vertAlign', NS) if rpr is not None else None
        fmt = (f('b'), f('i'), va.get(q('val')) if va is not None else None, rpr.find('w:sz', NS).get(q('val')) if rpr is not None and rpr.find('w:sz', NS) is not None else None)
        for c in r:
            n = etree.QName(c).localname
            t = c.text or '' if n == 't' else '\t' if n == 'tab' else None
            if t is None: continue
            if out and out[-1][1] == fmt: out[-1] = (out[-1][0] + t, fmt)
            else: out.append((t, fmt))
    return [(t, f) for t, f in out if t]
def canon(el):
    return etree.tostring(el, method='c14n')
def summary(path):
    body = etree.fromstring(zipfile.ZipFile(path).read('word/document.xml')).find('w:body', NS)
    items = []
    for el in body:
        n = etree.QName(el).localname
        if n == 'p':
            if el.findall('.//w:drawing', NS) or el.findall('.//m:oMath', NS):
                items.append(('copy-p', canon(el)))
                continue
            ppr = el.find('w:pPr', NS)
            items.append(('p', canon(ppr) if ppr is not None else b'', runs(el)))
        elif n == 'tbl':
            cells = []
            for tr in el.findall('w:tr', NS):
                cells.append([runs(tc) for tc in tr.findall('w:tc', NS)])
            tcopy = etree.fromstring(canon(el))
            for t in tcopy.iter(q('t')): t.text = ''
            items.append(('tbl', cells, etree.tostring(tcopy).count(b'<w:tcPr')))
        else:
            items.append((n, canon(el)))
    return items
a, b = summary(sys.argv[1]), summary(sys.argv[2])
print('elements:', len(a), 'vs', len(b))
diffs = [(i, x, y) for i, (x, y) in enumerate(zip(a, b)) if x != y]
print('differing elements:', len(diffs))
for i, x, y in diffs[:5]:
    print('---', i, str(x)[:300]); print('+++', i, str(y)[:300])

sys.exit(1 if diffs or len(a) != len(b) else 0)
