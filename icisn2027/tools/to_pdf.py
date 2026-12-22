#!/usr/bin/env python
"""Export a Word file to PDF with LibreOffice and report its pages, for checking length and
layout. Without Times New Roman, LibreOffice uses Liberation Serif, which has the same metrics.
Two Linux packages matter: libreoffice-math (without it no equation shows) and hyphen-en-us
(without it LibreOffice does not hyphenate as Word does, and the text runs about 13 lines longer).
With both, the page count should be close to Word's. Check the final count in Word itself.

The export works on a temporary copy, so the Word file is not changed. The copy works around three
LibreOffice faults:
  - a lone + or - as a superscript (p^+ in equation (2)) prints as an inverted question mark, so
    these signs are marked as plain text
  - some words that are split over two lines lose their hyphen, so the export is repeated with a
    soft hyphen at each of these points until none is left
  - names marked "do not check spelling" (metapath2vec) are hyphenated, which Word does not do, so
    they get no language in the copy

    python icisn2027/tools/to_pdf.py icisn2027/build/paper_en.docx
"""

import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

from lxml import etree

M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
SIGNS = {'+': '+', '-': '\u2212', '\u2212': '\u2212'}
WORD = r'[^\W\d_]+'
ROUNDS = 8


def document_xml(path):
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read('word/document.xml'))


def copy_for_libreoffice(src, dst, splits):
    """Copy a .docx with the three workarounds; splits is a set of (left, right) word parts."""
    root = document_xml(src)
    for run in root.iterfind(f'.//{M}sup/{M}r'):
        text = run.find(f'{M}t')
        if text is None or text.text not in SIGNS:
            continue
        text.text = SIGNS[text.text]
        props = run.find(f'{M}rPr')
        if props is None:
            props = etree.Element(f'{M}rPr')
            run.insert(0, props)
        for child in list(props):
            props.remove(child)
        etree.SubElement(props, f'{M}nor')
    for mark in root.iter(f'{W}noProof'):
        lang = etree.Element(f'{W}lang')
        lang.set(f'{W}val', 'zxx')
        mark.getparent().append(lang)
    for text in root.iter(f'{W}t'):
        for left, right in splits:
            text.text = re.sub(rf'\b{left}{right}\b', f'{left}\u00ad{right}', text.text or '')
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'word/document.xml':
                data = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
            zout.writestr(item, data)


def lost_hyphens(docx, pdf):
    """The words that the PDF splits over two lines without a hyphen, as (left, right) parts."""
    paragraphs = (''.join(t.text or '' for t in p.iter(f'{W}t')) for p in document_xml(docx).iter(f'{W}p'))
    words = re.findall(WORD, ' '.join(paragraphs))
    known, neighbours = set(words), set(zip(words, words[1:]))
    out = subprocess.run(['pdftotext', '-layout', pdf, '-'], capture_output=True, text=True).stdout
    lines = [line.strip() for line in out.replace('\f', '\n').split('\n') if line.strip()]
    lost = set()
    for first, second in zip(lines, lines[1:]):
        left, right = re.search(WORD + '$', first), re.match(WORD, second)
        if left and right and left[0] + right[0] in known and (left[0], right[0]) not in neighbours:
            lost.add((left[0], right[0]))
    return lost


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('docx')
    ap.add_argument('--outdir', default=None, help='default: next to the .docx')
    args = ap.parse_args()
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if not soffice:
        sys.exit('LibreOffice (soffice) is not installed')
    outdir = args.outdir or os.path.dirname(os.path.abspath(args.docx))
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(args.docx))[0] + '.pdf')
    splits, lost = set(), set()
    # a private profile: no clash with a running LibreOffice
    with tempfile.TemporaryDirectory() as profile, tempfile.TemporaryDirectory() as work:
        copy = os.path.join(work, os.path.basename(args.docx))
        for _ in range(ROUNDS):
            copy_for_libreoffice(args.docx, copy, splits)
            subprocess.run([soffice, f'-env:UserInstallation=file://{profile}', '--headless', '--convert-to', 'pdf',
                            '--outdir', outdir, copy], check=True, stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL, timeout=600)
            lost = lost_hyphens(args.docx, pdf) if shutil.which('pdftotext') else set()
            if not lost - splits:
                break
            splits |= lost
    pages = None
    if shutil.which('pdfinfo'):
        info = subprocess.run(['pdfinfo', pdf], capture_output=True, text=True).stdout
        pages = next((l.split()[-1] for l in info.splitlines() if l.startswith('Pages:')), None)
    print(f'{pdf}: {pages or "?"} pages')
    if lost:
        print('  split without a hyphen: ' + ', '.join('|'.join(s) for s in sorted(lost)))


if __name__ == '__main__':
    main()
