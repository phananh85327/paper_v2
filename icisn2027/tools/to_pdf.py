#!/usr/bin/env python
"""Export a Word file to PDF and report its pages, for checking length and layout.

On Windows the export runs in Word if it is installed, so the pages are Word's own. Everywhere else,
or with --libreoffice, it runs in LibreOffice.

Without Times New Roman, LibreOffice uses Liberation Serif, which has the same metrics.
Two Linux packages matter: libreoffice-math (without it no equation shows) and hyphen-en-us
(without it LibreOffice does not hyphenate as Word does, and the text runs about 13 lines longer).
With both, the page count should be close to Word's. Check the final count in Word itself.

LibreOffice works on a temporary copy, so the Word file is not changed. The copy works around three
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
from pathlib import Path

from lxml import etree

M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
SIGNS = {'+': '+', '-': '\u2212', '\u2212': '\u2212'}
WORD = r'[^\W\d_]+'
ROUNDS = 8
# Word prints the PDF and counts the pages; the two paths come in as environment variables, so that
# spaces and accents in folder names do no harm
WORD_SCRIPT = """
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($env:PAPER_DOCX, $false, $true)
    $doc.Repaginate()
    $pages = $doc.ComputeStatistics(2)
    $doc.ExportAsFixedFormat($env:PAPER_PDF, 17)
    Write-Output "PAGES=$pages"
    $doc.Close(0)
} finally {
    $word.Quit()
}
"""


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
    out = subprocess.run(['pdftotext', '-layout', pdf, '-'], capture_output=True, encoding='utf-8', errors='replace').stdout
    lines = [line.strip() for line in out.replace('\f', '\n').split('\n') if line.strip()]
    lost = set()
    for first, second in zip(lines, lines[1:]):
        left, right = re.search(WORD + '$', first), re.match(WORD, second)
        if left and right and left[0] + right[0] in known and (left[0], right[0]) not in neighbours:
            lost.add((left[0], right[0]))
    return lost


def find_libreoffice():
    """The LibreOffice program, also where Windows and macOS install it without a search path."""
    places = [shutil.which('soffice'), shutil.which('libreoffice'),
              '/Applications/LibreOffice.app/Contents/MacOS/soffice']
    for var in ('ProgramW6432', 'ProgramFiles', 'ProgramFiles(x86)'):
        if os.environ.get(var):
            places += [os.path.join(os.environ[var], 'LibreOffice', 'program', name) for name in ('soffice.com', 'soffice.exe')]
    return next((p for p in places if p and os.path.isfile(p)), None)


def with_word(docx, pdf):
    """Export with Word on Windows. Returns its page count, or None if Word cannot do it."""
    powershell = shutil.which('powershell') or shutil.which('pwsh')
    if os.name != 'nt' or not powershell:
        return None
    env = dict(os.environ, PAPER_DOCX=docx, PAPER_PDF=pdf)
    tmp = tempfile.mkdtemp()
    try:
        script = Path(tmp, 'export.ps1')
        script.write_text(WORD_SCRIPT, encoding='ascii')
        run = subprocess.run([powershell, '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', str(script)],
                             env=env, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=300)
    except (OSError, subprocess.TimeoutExpired):
        return None
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    pages = re.search(rb'PAGES=(\d+)', run.stdout)
    return int(pages[1]) if pages and os.path.isfile(pdf) else None


def with_libreoffice(soffice, docx, pdf):
    """Export with LibreOffice. Returns the words it split over two lines without a hyphen."""
    splits, lost = set(), set()
    tmp = tempfile.mkdtemp()  # holds the copy and a private profile: no clash with a running LibreOffice
    try:
        copy = os.path.join(tmp, os.path.splitext(os.path.basename(pdf))[0] + '.docx')
        profile = Path(tmp, 'profile').as_uri()
        for _ in range(ROUNDS):
            copy_for_libreoffice(docx, copy, splits)
            subprocess.run([soffice, f'-env:UserInstallation={profile}', '--headless', '--convert-to', 'pdf',
                            '--outdir', os.path.dirname(pdf), copy], check=True, stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL, timeout=600)
            lost = lost_hyphens(docx, pdf) if shutil.which('pdftotext') else set()
            if not lost - splits:
                break
            splits |= lost
    finally:
        shutil.rmtree(tmp, ignore_errors=True)  # Windows may still hold a file for a moment
    return lost


def count_pages(pdf):
    if shutil.which('pdfinfo'):
        info = subprocess.run(['pdfinfo', pdf], capture_output=True, encoding='utf-8', errors='replace').stdout
        for line in info.splitlines():
            if line.startswith('Pages:'):
                return int(line.split()[-1])
    return len(re.findall(rb'/Type\s*/Page\b(?!s)', Path(pdf).read_bytes())) or None


def export(docx, outdir=None, libreoffice_only=False):
    """(pdf, pages, program, problem): pdf is None if no program could make it."""
    docx = os.path.abspath(docx)
    pdf = os.path.join(os.path.abspath(outdir) if outdir else os.path.dirname(docx),
                       os.path.splitext(os.path.basename(docx))[0] + '.pdf')
    try:
        if os.path.exists(pdf):
            os.remove(pdf)
    except OSError:
        return None, None, None, f'{pdf} is open in another program'
    if not libreoffice_only:
        pages = with_word(docx, pdf)
        if pages:
            return pdf, pages, 'Word', None
    soffice = find_libreoffice()
    if not soffice:
        return None, None, None, ('Word could not export it and LibreOffice is' if os.name == 'nt' else 'LibreOffice is') + ' not installed'
    try:
        lost = with_libreoffice(soffice, docx, pdf)
    except (OSError, subprocess.SubprocessError) as e:
        return None, None, None, f'LibreOffice failed: {e}'
    if not os.path.isfile(pdf):
        return None, None, None, 'LibreOffice made no PDF'
    problem = 'split without a hyphen: ' + ', '.join('|'.join(w) for w in sorted(lost)) if lost else None
    return pdf, count_pages(pdf), 'LibreOffice', problem


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('docx')
    ap.add_argument('--outdir', default=None, help='default: next to the .docx')
    ap.add_argument('--libreoffice', action='store_true', help='use LibreOffice even where Word is installed')
    args = ap.parse_args()
    pdf, pages, program, problem = export(args.docx, args.outdir, args.libreoffice)
    if not pdf:
        sys.exit(f'no PDF: {problem}')
    print(f'{pdf}: {pages or "?"} pages ({program})')
    if problem:
        print(f'  {problem}')


if __name__ == '__main__':
    main()
