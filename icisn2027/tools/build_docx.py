#!/usr/bin/env python
"""Build the ICISN 2027 paper as a Word file: the template's body is replaced block by block
from a source file (see docxsrc.py). Styles, page setup, numbering and the equations come from the
template, so the result keeps its Springer layout. The figure and the tables' rules and alignment
come from the template too, unless the source sets them (options image= and align=).

    python icisn2027/tools/build_docx.py icisn2027/src/paper_en.txt icisn2027/build/paper_en.docx \
        --ties --page-numbers --numbers numbers.tex numbers_check.tex numbers_v3.tex
"""

import argparse
import copy
import os
import re
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.shared import Cm
from docx.text.paragraph import Paragraph
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docxsrc import load_numbers, parse_inline, parse_source, split_cells, tie  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, '..')
TEMPLATE = os.path.join(ROOT, 'template', 'teacher_vi.docx')
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
NS = {'w': W, 'm': M}
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


NAMES = re.compile('(metapath2vec)')  # names that must not be hyphenated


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


def pieces(text, numbers, keep):
    """The runs of parse_inline, split so that a name matching `keep` is a run of its own."""
    for t, bold, italic, vert in parse_inline(text, numbers):
        for part in keep.split(t) if keep else [t]:
            if part:
                yield part, bold, italic, vert, bool(keep and keep.fullmatch(part))


def make_runs(parent, text, numbers, base_rpr=None, keep=None):
    """Append w:r elements for marked-up text to parent (a w:p). A name matching `keep` is marked
    "do not check spelling", which also stops Word from hyphenating it."""
    for t, bold, italic, vert, name in pieces(text, numbers, keep):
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
        if name:
            etree.SubElement(rpr, q('noProof'))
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


# the order Word's schema requires for the children of w:pPr
PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
             'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
             'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
             'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
             'sectPr', 'pPrChange']


def set_ppr(ppr, tag, **attrs):
    """Set one paragraph property, keeping its other attributes and the schema's order."""
    el = ppr.find('w:' + tag, NS)
    if el is None:
        el = etree.Element(q(tag))
        rank = PPR_ORDER.index(tag)
        after = [k for k in ppr if PPR_ORDER.index(etree.QName(k).localname) < rank]
        ppr.insert(len(after), el)
    for k, v in attrs.items():
        el.set(q(k), str(v))
    return el


def insert_figure(doc, paragraph, stem, width_cm, alt):
    """The template's figure paragraph with <stem>.png in it and <stem>.svg for Word 2016 and later,
    which show the SVG and use the PNG only as a fallback."""
    p = copy.deepcopy(paragraph)
    for child in list(p):
        if child.tag != q('pPr'):
            p.remove(child)
    doc.element.body.append(p)
    Paragraph(p, doc._body).add_run().add_picture(stem + '.png', width=Cm(width_cm))
    with open(stem + '.svg', 'rb') as fh:
        svg = Part(PackURI('/word/media/' + os.path.basename(stem) + '.svg'), 'image/svg+xml', fh.read(), doc.part.package)
    a, pr = '{http://schemas.openxmlformats.org/drawingml/2006/main}', '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
    asvg = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main'
    ext = etree.SubElement(etree.SubElement(p.find(f'.//{a}blip'), a + 'extLst'), a + 'ext')
    ext.set('uri', '{96DAC541-7B7A-43D3-8B79-37D633B846F1}')
    blip = etree.SubElement(ext, '{%s}svgBlip' % asvg, nsmap={'asvg': asvg})
    blip.set('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed', doc.part.relate_to(svg, RT.IMAGE))
    for side in 'TBLR':  # python-docx leaves these out, and LibreOffice then adds 3 mm at each side
        p.find(f'.//{pr}inline').set('dist' + side, '0')
    props = p.find(f'.//{pr}docPr')
    props.set('name', 'Figure 1')
    props.set('descr', alt)
    return p


def resize_table(tbl, n_rows, widths):
    """Give the template's table n_rows rows and one column per width (in twentieths of a point).
    Every new cell is formatted like the first cell of its row."""
    rows = tbl.findall('w:tr', NS)
    for _ in range(n_rows - len(rows)):
        rows[1].addnext(copy.deepcopy(rows[1]))
    for tr in rows[1:1 + max(0, len(rows) - n_rows)]:
        tbl.remove(tr)
    for tr in tbl.findall('w:tr', NS):
        cells = tr.findall('w:tc', NS)
        for w in widths:
            tc = copy.deepcopy(cells[0])
            tc.find('w:tcPr/w:tcW', NS).set(q('w'), str(w))
            tr.append(tc)
        for tc in cells:
            tr.remove(tc)
    grid = tbl.find('w:tblGrid', NS)
    for col in list(grid):
        grid.remove(col)
    for w in widths:
        etree.SubElement(grid, q('gridCol')).set(q('w'), str(w))


def format_table(tbl, align, groups):
    """Springer's table layout: three black rules (1.5 pt, 0.75 pt under the header, 1.5 pt), the
    table centred and never split over two pages, columns aligned as given, no hyphens in cells."""
    pr = tbl.find('w:tblPr', NS)
    old = pr.find('w:tblBorders', NS)
    new = etree.Element(q('tblBorders'))
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = etree.SubElement(new, q(side))
        rule = side in ('top', 'bottom')
        el.set(q('val'), 'single' if rule else 'nil')
        if rule:
            for k, v in (('sz', '12'), ('space', '0'), ('color', '000000')):
                el.set(q(k), v)
    pr.replace(old, new)
    jc = etree.Element(q('jc'))
    jc.set(q('val'), 'center')
    pr.find('w:tblW', NS).addnext(jc)
    rows = tbl.findall('w:tr', NS)
    for i, tr in enumerate(rows):
        cells = tr.findall('w:tc', NS)
        if len(cells) != len(align):
            raise ValueError(f'align has {len(align)} letters, the table has {len(cells)} columns')
        first, last = i == 1, i == len(rows) - 1
        for tc, a in zip(cells, align):
            if i == 0:
                borders = etree.Element(q('tcBorders'))
                el = etree.SubElement(borders, q('bottom'))
                for k, v in (('val', 'single'), ('sz', '6'), ('space', '0'), ('color', '000000')):
                    el.set(q(k), v)
                tc.find('w:tcPr/w:tcW', NS).addnext(borders)
                valign = etree.Element(q('vAlign'))
                valign.set(q('val'), 'bottom')
                tc.find('w:tcPr', NS).append(valign)
            for p in tc.findall('w:p', NS):
                ppr = p.find('w:pPr', NS)
                set_ppr(ppr, 'spacing', before=40 if i == 0 or first else 90 if i in groups else 10,
                        after=40 if i == 0 or last else 10)
                set_ppr(ppr, 'jc', val={'l': 'left', 'c': 'center', 'r': 'right'}[a])
                set_ppr(ppr, 'suppressAutoHyphens')
                keep = ppr.find('w:keepNext', NS)
                if not last:
                    set_ppr(ppr, 'keepNext')
                elif keep is not None:
                    ppr.remove(keep)


def drop_unused_images(doc):
    """Remove template images that no paragraph shows any more (the Vietnamese figure)."""
    xml = etree.tostring(doc.element).decode()
    for rid, rel in list(doc.part.rels.items()):
        if rel.reltype == RT.IMAGE and f'"{rid}"' not in xml:
            del doc.part.rels[rid]


def set_properties(doc, blocks, numbers):
    """Title and author of the file itself (shown by Word and PDF readers), taken from the source
    instead of the template, whose title and subject are the Vietnamese ones."""
    first = {}
    for b in blocks:
        first.setdefault(b['kind'], ' '.join(b['lines']))
    props = doc.core_properties
    for kind, name in (('papertitle', 'title'), ('author', 'author')):
        if kind in first:
            text = ''.join(run[0] for run in parse_inline(first[kind], numbers) if run[3] != 'superscript')
            setattr(props, name, text.rstrip('*').strip())
    props.subject = ''
    props.last_modified_by = ''


def add_page_numbers(doc):
    """A centred page number at the foot of every page, so that a comment can point to a page.
    The template keeps separate footers for odd and even pages, so both get one. Springer sets its
    own page numbers in the printed book."""
    section = doc.sections[0]
    for footer in (section.footer, section.even_page_footer):
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0]
        p.style = doc.styles['Footer']
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        field = etree.SubElement(p._p, q('fldSimple'))
        field.set(q('instr'), ' PAGE ')
        run = etree.SubElement(field, q('r'))
        etree.SubElement(etree.SubElement(run, q('rPr')), q('rStyle')).set(q('val'), 'PageNumber')
        etree.SubElement(run, q('t')).text = '1'


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('source')
    ap.add_argument('out')
    ap.add_argument('--template', default=TEMPLATE)
    ap.add_argument('--numbers', nargs='*', default=[], help='numbers files with \\setval lines')
    ap.add_argument('--ties', action='store_true', help='non-breaking spaces in HAN + LMSPS, M = 4, Table 2, ... and no hyphen in metapath2vec')
    ap.add_argument('--page-numbers', action='store_true', help='a centred page number at the foot of every page')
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
        if args.ties and kind != 'referenceitem':
            text = tie(text)
        if args.ties and kind == 'author':
            text = re.sub('(?<!,) ', '\u00a0', text)  # each name stays on one line
        if args.ties and kind == 'address':
            text = text.replace('Ho Chi Minh City,', 'Ho\u00a0Chi\u00a0Minh\u00a0City,')
        where = f"{args.source}:{b['line_no']}"
        try:
            if kind == 'figure':
                model = figures[int(attrs.get('copy', 1)) - 1]
                if 'before' in attrs:
                    model = copy.deepcopy(model)
                    set_ppr(model.find('w:pPr', NS), 'spacing', before=round(float(attrs['before']) * 20))
                if 'image' in attrs:
                    alt = ''.join(run[0] for run in parse_inline(' '.join(b['lines']), numbers))
                    append(insert_figure(doc, model, os.path.join(ROOT, attrs['image']), float(attrs['width']), alt))
                else:
                    append(copy.deepcopy(model))
                continue
            if kind == 'equation':
                append(copy.deepcopy(equations[int(attrs['copy']) - 1]))
                continue
            if kind == 'table':
                tbl = copy.deepcopy(tables[int(attrs['copy']) - 1])
                if 'widths' in attrs:
                    resize_table(tbl, len(b['lines']), [int(w) for w in attrs['widths'].split(',')])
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
                if 'align' in attrs:
                    format_table(tbl, attrs['align'], {int(n) for n in attrs.get('groups', '').split(',') if n})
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
            if 'jc' in attrs:
                set_ppr(ppr, 'jc', val=attrs['jc'])
            if 'before' in attrs:
                set_ppr(ppr, 'spacing', before=round(float(attrs['before']) * 20))
            if len(ppr):
                p.append(ppr)
            base = None
            if 'size' in attrs:  # every run at this size (half-points in Word)
                base = etree.Element(q('rPr'))
                etree.SubElement(base, q('sz')).set(q('val'), str(round(float(attrs['size']) * 2)))
            if text:
                make_runs(p, text, numbers, base, NAMES if args.ties else None)
            append(p)
        except (ValueError, KeyError, IndexError) as e:
            sys.exit(f'{where}: {e}')

    drop_unused_images(doc)
    set_properties(doc, blocks, numbers)
    if args.page_numbers:
        add_page_numbers(doc)
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    try:
        doc.save(args.out)
    except PermissionError:
        sys.exit(f'{args.out} is open in another program. Close it and build again.')
    print(f'{args.out}: {len(blocks)} blocks')


if __name__ == '__main__':
    main()
