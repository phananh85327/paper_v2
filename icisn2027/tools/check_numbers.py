#!/usr/bin/env python
"""Check the numbers of a source file (see docxsrc.py): every {v:key} / {vt:key} must exist in
the numbers files, and every number typed into the text is listed with the numbers-file keys
whose value it matches, so it can be checked by hand. Citations, figure, table and equation
numbers, set names (M2, a1, c-4), Hit@10 and the reference list are left out.

    python icisn2027/tools/check_numbers.py icisn2027/src/paper_en.txt \
        --numbers numbers.tex numbers_check.tex numbers_v3.tex
Exit status 1 if a placeholder is unknown, or with --strict if a typed number matches no value.
"""

import argparse
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docxsrc import load_numbers, parse_source, split_cells, trim  # noqa: E402

PLACEHOLDER = re.compile(r'\{(v|vt):([A-Za-z0-9-]+)\}')
NUMBER = re.compile(r'(?<![\w@.,])[−-]?\d[\d.,]*(?<![.,])%?')
SKIP = [
    re.compile(r'\[\s*\d+(?:\s*[,–-]\s*\d+)*\s*\]'),             # citations [17], [13, 16, 19]
    re.compile(r'\b(?:Fig\.|Figs\.|Figure|Figures|Table|Tables|Section|Sections|Sect\.|Sects\.|Eq\.|Eqs\.|Hình|Bảng|Mục)\s+'
               r'\(?\d+(?:\.\d+)*\)?(?:\s*(?:,|and|or|to|–|-|và|hoặc)\s*\(?\d+(?:\.\d+)*\)?)*'),
    re.compile(r'\(\d\)'),                                       # equation numbers (1)
    re.compile(r'\b(?:M[1-8]|[ac][12]?(?:[–-][46])?)\b'),        # set names
    re.compile(r'[A-Za-z]+@\d+'),                                # Hit@10, NDCG@10
    re.compile(r'\bTop-?\d+\b', re.I),
    re.compile(r'\b(?:RTX\s*\d+|CUDA\s*[\d.]+|Python\s*[\d.]+|PyTorch\s*[\d.]+)'),
    re.compile(r'\b[A-Za-z]+\d+[A-Za-z0-9]*\b'),                 # identifiers like L2, p1
]


def scan(text):
    """Typed numbers in text, after removing placeholders and the patterns in SKIP."""
    t = PLACEHOLDER.sub(' ', text)
    t = re.sub(r'\\(.)', r'\1', t)
    for pat in SKIP:
        t = pat.sub(' ', t)
    return [m.group(0) for m in NUMBER.finditer(t)]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('source')
    ap.add_argument('--numbers', nargs='+', required=True)
    ap.add_argument('--strict', action='store_true')
    args = ap.parse_args()
    numbers = load_numbers(args.numbers)
    by_value = {}
    for k, v in numbers.items():
        for form in {v, trim(v)}:
            by_value.setdefault(form, []).append(k)
            unsigned = form.lstrip('+-\u2212')
            if unsigned != form:
                by_value.setdefault(unsigned, []).append(k)
    with open(args.source, encoding='utf-8') as fh:
        blocks = parse_source(fh.read())
    unknown, typed, unmatched = [], [], 0
    for b in blocks:
        if b['kind'] in ('referenceitem', 'figure', 'equation'):
            continue
        texts = [c for line in b['lines'] for c in split_cells(line)] if b['kind'] == 'table' else [' '.join(b['lines'])]
        for text in texts:
            for kind, key in PLACEHOLDER.findall(text):
                if key not in numbers:
                    unknown.append((b['line_no'], key))
            for n in scan(text):
                bare = n.replace('−', '-').rstrip('%').lstrip('-')
                keys = by_value.get(bare, [])
                trivial = re.fullmatch(r'\d', bare) is not None
                if not keys and not trivial:
                    unmatched += 1
                typed.append((b['line_no'], n, keys, trivial))
    used = sum(len(PLACEHOLDER.findall(' '.join(b['lines']))) for b in blocks)
    print(f'{args.source}: {used} placeholders, {len(unknown)} unknown; {len(typed)} typed numbers, '
          f'{unmatched} of them match no value')
    for line, key in unknown:
        print(f'  line {line}: unknown key {key}')
    for line, n, keys, trivial in typed:
        if trivial and not keys:
            continue
        print(f'  line {line}: {n:>10}  ' + (', '.join(keys[:4]) if keys else '-- not in the numbers files'))
    if unknown or (args.strict and unmatched):
        sys.exit(1)


if __name__ == '__main__':
    main()
