#!/usr/bin/env python
"""List the blocks of the English source that are still in Vietnamese (any letter with a
Vietnamese diacritic or đ), by section, so each phase can see what is left.

    python icisn2027/tools/progress.py icisn2027/src/paper_en.txt
"""

import argparse
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docxsrc import parse_source  # noqa: E402

VI = re.compile('[àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]', re.I)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source')
    args = ap.parse_args()
    with open(args.source, encoding='utf-8') as fh:
        blocks = parse_source(fh.read())
    section, left, total = 'front matter', {}, 0
    for b in blocks:
        text = ' '.join(b['lines'])
        if b['kind'] == 'heading1':
            section = text
        if not text:
            continue
        total += 1
        if VI.search(text):
            left.setdefault(section, []).append(b)
    n = sum(len(v) for v in left.values())
    print(f'{args.source}: {total - n} of {total} text blocks in English, {n} still in Vietnamese')
    for sec, bs in left.items():
        print(f'  {sec}: {len(bs)} block(s), lines ' + ', '.join(str(b["line_no"]) for b in bs))


if __name__ == '__main__':
    main()
