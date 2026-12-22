#!/usr/bin/env python
"""Build the ICISN 2027 paper as a Word file: the template's body is replaced block by block
from a source file (see docxsrc.py). Styles, page setup, numbering, the equations, the figure
and the tables' formatting all come from the template, so the result keeps its Springer layout.

    python icisn2027/tools/build_docx.py icisn2027/src/paper_en.txt icisn2027/build/paper_en.docx \
        --numbers numbers.tex numbers_check.tex numbers_v3.tex
"""

import argparse
import copy
import os
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docxsrc import load_numbers, parse_inline, parse_source, split_cells  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, '..', 'template', 'teacher_vi.docx')
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
NS = {'w': W, 'm': M}
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


def q(tag):
    return '{%s}%s' % (W, tag)


# the order Word's schema requires for the children of w:rPr
RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike',
             'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden',
             'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect',
             'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout',
             'specVanish', 'oMath']


def sort_rpr(rpr):
    kids = list(rpr)
    for k in kids:
        rpr.remove(k)
    rank = {name: i for i, name in enumerate(RPR_ORDER)}
    for k in sorted(kids, key=lambda e: rank.get(etree.QName(e).localname, len(RPR_ORDER))):
        rpr.append(k)


def make_runs(parent, text, numbers, base_rpr=None):
    """Append w:r elements for marked-up text to parent (a w:p)."""
    for t, bold, italic, vert in parse_inline(text, numbers):
        r = etree.SubElement(parent, q('r'))
        rpr = copy.deepcopy(base_rpr) if base_rpr is not None else etree.Element(q('rPr'))
        for tag, on in (('b', bold), ('bCs', bold), ('i', italic), ('iCs', italic)):
            if on and rpr.find('w:' + tag, NS) is None:
                etree.SubElement(rpr, q(tag))
        if vert:
            va = rpr.find('w:vertAlign', NS)
            if va is None:
                va = etree.SubElement(rpr, q('vertAlign'))
            va.set(q('val'), vert)
        if len(rpr):
            sort_rpr(rpr)
            r.append(rpr)
        if t == '\t':
            etree.SubElement(r, q('tab'))
        else:
            te = etree.SubElement(r, q('t'))
            te.text = t
            te.set(XML_SPACE, 'preserve')


def fill_cell(tc, text, numbers):
    paras = tc.findall('w:p', NS)
    p = paras[0]
    runs = p.findall('w:r', NS)
    base = runs[0].find('w:rPr', NS) if runs else None
    base = copy.deepcopy(base) if base is not None else None
    for child in list(p):
        if etree.QName(child).localname != 'pPr':
            p.remove(child)
    for extra in paras[1:]:
        tc.remove(extra)
    make_runs(p, text, numbers, base)


def set_properties(doc, blocks, numbers):
    """Title and author of the file itself (shown by Word and PDF readers), taken from the source
    instead of the template, whose title and subject are the Vietnamese ones."""
    first = {}
    for b in blocks:
        first.setdefault(b['kind'], ' '.join(b['lines']))
    props = doc.core_properties
    for kind, name in (('papertitle', 'title'), ('author', 'author')):
        if kind in first:
            text = ''.join(run[0] for run in parse_inline(first[kind], numbers))
            setattr(props, name, text.rstrip('*').strip())
    props.subject = ''
    props.last_modified_by = ''


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('source')
    ap.add_argument('out')
    ap.add_argument('--template', default=TEMPLATE)
    ap.add_argument('--numbers', nargs='*', default=[], help='numbers files with \\setval lines')
    args = ap.parse_args()

    numbers = load_numbers(args.numbers)
    with open(args.source, encoding='utf-8') as fh:
        blocks = parse_source(fh.read())

    doc = Document(args.template)
    body = doc.element.body
    tkids = list(body)
    figures = [el for el in tkids if el.tag == q('p') and el.findall('.//w:drawing', NS)]
    equations = [el for el in tkids if el.tag == q('p') and el.findall('.//m:oMath', NS)]
    tables = [el for el in tkids if el.tag == q('tbl')]
    sect = body.find('w:sectPr', NS)
    for el in tkids:
        if el is not sect:
            body.remove(el)

    def append(el):
        sect.addprevious(el)

    for b in blocks:
        kind, attrs, text = b['kind'], b['attrs'], ' '.join(b['lines'])
        where = f"{args.source}:{b['line_no']}"
        try:
            if kind == 'figure':
                if 'copy' in attrs:
                    append(copy.deepcopy(figures[int(attrs['copy']) - 1]))
                else:
                    p = doc.add_paragraph(style='p1a')  # appended before sectPr
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.keep_with_next = True
                    p.add_run().add_picture(attrs['image'], width=Cm(float(attrs['width'])))
                continue
            if kind == 'equation':
                append(copy.deepcopy(equations[int(attrs['copy']) - 1]))
                continue
            if kind == 'table':
                tbl = copy.deepcopy(tables[int(attrs['copy']) - 1])
                if b['lines']:
                    rows = tbl.findall('w:tr', NS)
                    if len(rows) != len(b['lines']):
                        raise ValueError(f'{len(b["lines"])} rows given, the template table has {len(rows)}')
                    for tr, line in zip(rows, b['lines']):
                        tcs = tr.findall('w:tc', NS)
                        cells = split_cells(line)
                        if len(cells) != len(tcs):
                            raise ValueError(f'row "{line[:40]}": {len(cells)} cells, the template row has {len(tcs)}')
                        for tc, cell in zip(tcs, cells):
                            fill_cell(tc, cell, numbers)
                append(tbl)
                continue
            p = etree.Element(q('p'))
            if 'ppr' in attrs:
                ppr = copy.deepcopy(tkids[int(attrs['ppr'])].find('w:pPr', NS))
            else:
                ppr = etree.Element(q('pPr'))
            for st in ppr.findall('w:pStyle', NS):
                ppr.remove(st)
            if kind != 'Normal':
                st = etree.Element(q('pStyle'))
                st.set(q('val'), kind)
                ppr.insert(0, st)
            if len(ppr):
                p.append(ppr)
            base = None
            if 'size' in attrs:  # every run at this size (half-points in Word)
                base = etree.Element(q('rPr'))
                etree.SubElement(base, q('sz')).set(q('val'), str(round(float(attrs['size']) * 2)))
            if text:
                make_runs(p, text, numbers, base)
            append(p)
        except (ValueError, KeyError, IndexError) as e:
            sys.exit(f'{where}: {e}')

    set_properties(doc, blocks, numbers)
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    doc.save(args.out)
    print(f'{args.out}: {len(blocks)} blocks')


if __name__ == '__main__':
    main()
