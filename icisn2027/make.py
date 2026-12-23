#!/usr/bin/env python
"""Build the ICISN 2027 paper with one command, from any folder:

    python icisn2027/make.py            Word file, number check and PDF
    python icisn2027/make.py --no-pdf   Word file and number check only

Works on Windows, macOS and Linux with Python 3.9 or later. Install the two packages once with

    python -m pip install -r icisn2027/requirements.txt

The files go to icisn2027/build/. The PDF comes from Word on Windows, which also gives Word's own
page count, and from LibreOffice elsewhere or when Word is not installed. If neither works, the
Word file is still there: open it and save it as PDF.
"""

import argparse
import importlib.util
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TOOLS = os.path.join(HERE, 'tools')
NUMBERS = ['numbers.tex', 'numbers_check.tex', 'numbers_v3.tex']
SOURCE = os.path.join(HERE, 'src', 'paper_en.txt')
DOCX = os.path.join(HERE, 'build', 'paper_en.docx')
MAX_PAGES = 10


def tool(name, *args):
    """Run one of the tools with this Python and return its output, or stop with its error."""
    env = dict(os.environ, PYTHONIOENCODING='utf-8')
    run = subprocess.run([sys.executable, os.path.join(TOOLS, name), *args], cwd=ROOT, env=env, stdout=subprocess.PIPE,
                         stderr=subprocess.STDOUT, encoding='utf-8', errors='replace')
    if run.returncode:
        sys.exit(f'{name} stopped:\n{run.stdout.strip()}')
    return run.stdout.strip()


def main():
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(errors='replace')  # a console that cannot show a letter prints "?" instead of failing
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--no-pdf', action='store_true', help='build the Word file only')
    args = ap.parse_args()

    if sys.version_info < (3, 9):
        sys.exit(f'Python 3.9 or later is needed, this is {sys.version.split()[0]}.')
    if any(importlib.util.find_spec(name) is None for name in ('docx', 'lxml')):
        try:
            needed = os.path.relpath(os.path.join(HERE, 'requirements.txt'))
        except ValueError:  # another drive on Windows
            needed = os.path.join(HERE, 'requirements.txt')
        needed = f'"{needed}"' if ' ' in needed else needed
        sys.exit(f'Two Python packages are needed. Install them once with\n\n    python -m pip install -r {needed}\n\n'
                 f'for this Python: {sys.executable}')

    numbers = ['--numbers', *(os.path.join(ROOT, n) for n in NUMBERS)]
    tool('build_docx.py', SOURCE, DOCX, '--ties', '--page-numbers', *numbers)
    print(f'Word file: {DOCX}')
    check = tool('check_numbers.py', SOURCE, *numbers)
    if ', 0 unknown;' not in check:
        sys.exit(f'The text uses a number that is not in the numbers files:\n{check}')
    print('Numbers:   every placeholder has a value')
    if args.no_pdf:
        return

    sys.path.insert(0, TOOLS)
    import to_pdf
    pdf, pages, program, problem = to_pdf.export(DOCX)
    if not pdf:
        print(f'PDF:       not made ({problem}).\n           Open the Word file and save it as PDF.')
        return
    print(f'PDF:       {pdf} (made with {program})')
    if pages:
        print(f'Pages:     {pages}' + ('' if pages <= MAX_PAGES else f', but ICISN accepts at most {MAX_PAGES}'))
        if program != 'Word':
            print('           Check the count in Word too, as it breaks lines a little differently.')


if __name__ == '__main__':
    main()
