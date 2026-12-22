#!/usr/bin/env python
"""Write a Word file as a block source (see docxsrc.py): one block per body paragraph or table,
with bold, italic, superscript and subscript as inline markup. Figures and equations become
"copy" blocks, and so do tables, followed by their cell text.

    python icisn2027/tools/docx_to_source.py icisn2027/template/teacher_vi.docx icisn2027/src/paper_vi.txt
"""

import argparse
import os
import sys
import zipfile

from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docxsrc import escape  # noqa: E402

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
NS = {'w': W, 'm': M}


def q(tag):
    return '{%s}%s' % (W, tag)


def run_format(r):
    rpr = r.find('w:rPr', NS)
    if rpr is None:
        return False, False, None
    def on(tag):
        e = rpr.find('w:' + tag, NS)
        return e is not None and e.get(q('val')) not in ('0', 'false')
    va = rpr.find('w:vertAlign', NS)
    vert = va.get(q('val')) if va is not None and va.get(q('val')) in ('superscript', 'subscript') else None
    return on('b'), on('i'), vert


def paragraph_markup(p):
    pieces = []  # (text, bold, italic, vert)
    for r in p.iter(q('r')):  # Word runs only: equation runs are m:r
        b, i, v = run_format(r)
        for c in r:
            name = etree.QName(c).localname
            if name == 't':
                pieces.append((c.text or '', b, i, v))
            elif name == 'tab':
                pieces.append(('\t', b, i, v))
    merged = []
    for t, b, i, v in pieces:
        if merged and merged[-1][1:] == (b, i, v):
            merged[-1] = (merged[-1][0] + t, b, i, v)
        else:
            merged.append((t, b, i, v))
    # emit bold/italic as toggles at each change ('**' bold, '*' italic, '***' both), so
    # neighbouring runs with different formatting stay unambiguous
    out, cur_b, cur_i = [], False, False
    for t, b, i, v in merged:
        if not t:
            continue
        s = escape(t)
        if v == 'superscript':
            s = '^{' + s + '}'
        elif v == 'subscript':
            s = '_{' + s + '}'
        out.append(('**' if b != cur_b else '') + ('*' if i != cur_i else ''))
        cur_b, cur_i = b, i
        out.append(s)
    out.append(('**' if cur_b else '') + ('*' if cur_i else ''))
    return ''.join(out)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('docx')
    ap.add_argument('out')
    args = ap.parse_args()
    body = etree.fromstring(zipfile.ZipFile(args.docx).read('word/document.xml')).find('w:body', NS)
    lines = ['%% Source written by docx_to_source.py from ' + os.path.basename(args.docx) + '.',
             '%% Blocks follow the template body in order; see tools/docxsrc.py for the format.']
    n_fig = n_eq = n_tbl = 0
    for idx, el in enumerate(body):
        tag = etree.QName(el).localname
        if tag == 'p':
            if el.findall('.//w:drawing', NS):
                n_fig += 1
                lines += ['', f'::figure copy={n_fig}']
                continue
            if el.findall('.//m:oMath', NS):
                n_eq += 1
                lines += ['', f'::equation copy={n_eq}']
                continue
            ppr = el.find('w:pPr', NS)
            st = ppr.find('w:pStyle', NS) if ppr is not None else None
            style = st.get(q('val')) if st is not None else 'Normal'
            extra = ppr is not None and any(etree.QName(c).localname not in ('pStyle', 'rPr') for c in ppr)
            head = f'::{style}' + (f' ppr={idx}' if extra else '')
            # a size set on every text run (e.g. a 9 pt note under a table) becomes size=<pt>
            sizes = set()
            for r in el.iter(q('r')):
                if ''.join(t.text or '' for t in r.findall('w:t', NS)).strip():
                    sz = r.find('w:rPr/w:sz', NS)
                    sizes.add(sz.get(q('val')) if sz is not None else None)
            if len(sizes) == 1 and None not in sizes:
                head += f' size={int(next(iter(sizes))) / 2:g}'
            lines += ['', head]
            text = paragraph_markup(el)
            if text.strip():
                lines.append(text)
        elif tag == 'tbl':
            n_tbl += 1
            lines += ['', f'::table copy={n_tbl}']
            for tr in el.findall('w:tr', NS):
                cells = []
                for tc in tr.findall('w:tc', NS):
                    paras = tc.findall('w:p', NS)
                    texts = [paragraph_markup(p) for p in paras]
                    if sum(1 for t in texts if t.strip()) > 1:
                        print(f'warning: table {n_tbl} has a cell with several paragraphs; joined', file=sys.stderr)
                    cells.append(' '.join(t for t in texts if t.strip()))
                lines.append(' | '.join(cells))
        elif tag == 'sectPr':
            continue
        else:
            print(f'warning: body element {tag} at {idx} not written', file=sys.stderr)
    with open(args.out, 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(lines) + '\n')
    print(f'{args.out}: {sum(1 for l in lines if l.startswith("::"))} blocks '
          f'({n_fig} figure, {n_eq} equations, {n_tbl} tables)')


if __name__ == '__main__':
    main()
