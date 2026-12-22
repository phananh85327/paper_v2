#!/usr/bin/env python
"""Export a Word file to PDF with LibreOffice and report its pages, for checking length and
layout. Without Times New Roman, LibreOffice uses Liberation Serif, which has the same metrics,
so the page count matches Word closely; check the final count in Word itself. Equations need
LibreOffice's Math module (the libreoffice-math package), and even with it LibreOffice draws
the nested brackets of equation (2) as an inverted question mark; Word draws them correctly.

    python icisn2027/tools/to_pdf.py icisn2027/build/paper_en.docx
"""

import argparse
import os
import shutil
import subprocess
import sys
import tempfile


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('docx')
    ap.add_argument('--outdir', default=None, help='default: next to the .docx')
    args = ap.parse_args()
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if not soffice:
        sys.exit('LibreOffice (soffice) is not installed')
    outdir = args.outdir or os.path.dirname(os.path.abspath(args.docx))
    with tempfile.TemporaryDirectory() as profile:  # a private profile: no clash with a running LibreOffice
        subprocess.run([soffice, f'-env:UserInstallation=file://{profile}', '--headless', '--convert-to', 'pdf',
                        '--outdir', outdir, args.docx], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                       timeout=600)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(args.docx))[0] + '.pdf')
    pages = None
    if shutil.which('pdfinfo'):
        info = subprocess.run(['pdfinfo', pdf], capture_output=True, text=True).stdout
        pages = next((l.split()[-1] for l in info.splitlines() if l.startswith('Pages:')), None)
    print(f'{pdf}: {pages or "?"} pages')


if __name__ == '__main__':
    main()
