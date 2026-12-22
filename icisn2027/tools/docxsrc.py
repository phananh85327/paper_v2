"""Shared pieces of the ICISN 2027 build: the block source format, inline markup, and the
numbers files.

Source format (one file per language, e.g. src/paper_en.txt):

    %% a comment line (ignored)
    ::papertitle
    Integrating LMSPS ...
    ::p1a ppr=8
    First paragraph after a heading ...
    ::table copy=2
    Header | Header | Header
    cell | cell | cell
    ::figure copy=1
    ::equation copy=2

A block starts with a line "::<style> [key=value ...]". <style> is the Word style id of the
template (papertitle, author, address, abstract, keywords, heading1, heading2, p1a, Normal,
figurecaption, tablecaption, equation, acknowlegments, referenceitem). The text lines that follow,
up to the next "::" line, are joined with single spaces. Keys:
    ppr=N      copy the paragraph properties of the template's body element N (alignment,
               keep-with-next, indents) instead of using the style alone
    size=PT    set every run of the paragraph to PT points (e.g. the 9 pt note under a table)
    jc=J       alignment of the paragraph: both (justified), center, left or right
    before=PT  space before the paragraph in points (e.g. 12 after a table)
    copy=N     figure / equation / table: copy the template's N-th one (1-based)
    image=P width=CM   figure: put P.png and P.svg (P is a path in icisn2027/) into the template's
               figure paragraph at CM centimetres wide; the block's text is the alternative text
    align=ABC  table: one letter per column (l, c, r). The table then gets Springer's three rules
               instead of a line under every row, and is centred
    widths=N,N table: new column widths in twentieths of a point. The table then takes the number
               of rows and columns of the source instead of the template's
    groups=N,N table with align: rows (1 = first row under the header) that start a new group and
               get a little space above

Inline markup inside text and table cells:
    **bold**  *italic*  ***bold italic***  ^{superscript}  _{subscript}  \\t (tab)
    {v:key}   a number from the numbers files, as written there (a leading '-' prints as the
              minus sign −, as LaTeX sets it)
    {vt:key}  the same without trailing zeros after the decimal point (3.0 -> 3), like \\valt
    \\*  \\^  \\_  \\{  \\}  \\|  \\\\   literal characters
Table rows are cells separated by " | "; one row per line, one cell per template cell.
"""

import re

SETVAL = re.compile(r'\\setval\{([^}]*)\}\{((?:[^{}]|\{[^{}]*\})*)\}')


def load_numbers(paths):
    """key -> value as printed, from \\setval lines (later files win)."""
    vals = {}
    for path in paths:
        with open(path, encoding='utf-8') as fh:
            for key, raw in SETVAL.findall(fh.read()):
                v = re.sub(r'\\ensuremath\{|\\detokenize\{|\$|\\,', '', raw)
                v = v.replace('}', '').replace('{', '').strip()
                # a negative number prints with a minus sign, as LaTeX sets it in math mode
                v = re.sub(r'^-(?=\d)', '\u2212', v)
                vals[key] = v
    return vals


def trim(value, mark='.'):
    """The value without trailing zeros after the decimal mark, as paper_v2's \\valt does:
    '3.0' -> '3', '0.010' -> '0.01'. Only `mark` counts as a decimal mark, so a thousands
    separator ('48,880' in English) is left alone."""
    m = re.escape(mark)
    value = re.sub(m + r'([0-9]*[1-9])0+$', lambda g: mark + g.group(1), value)
    return re.sub(m + r'0+$', '', value)


NBSP = '\u00a0'


def tie(text):
    """Marked-up text with non-breaking spaces where a line break reads badly: HAN + LMSPS, M = 4,
    p < 0.05, Table 2, Sect. 4.3 and before a citation. The longer metapath2vec + LMSPS may break,
    as keeping it whole stretches the line before it."""
    text = text.replace('HAN + LMSPS', f'HAN{NBSP}+{NBSP}LMSPS')
    text = re.sub(r'(?<=\*) ([=<]) (?=\d)', rf'{NBSP}\1{NBSP}', text)
    text = re.sub(r'\b(Table|Sects?\.|Fig\.|Figure|Dr\.) (?=[0-9A-Z])', rf'\1{NBSP}', text)
    return re.sub(r' (?=\[\d)', NBSP, text)


def parse_source(text):
    """List of blocks: dict(kind, attrs, lines, line_no)."""
    blocks, cur = [], None
    for no, line in enumerate(text.split('\n'), 1):
        if line.startswith('%%'):
            continue
        if line.startswith('::'):
            head = line[2:].split()
            if not head:
                raise ValueError(f'line {no}: empty block header')
            attrs = {}
            for tok in head[1:]:
                if '=' not in tok:
                    raise ValueError(f'line {no}: attribute without "=": {tok}')
                k, v = tok.split('=', 1)
                attrs[k] = v
            cur = {'kind': head[0], 'attrs': attrs, 'lines': [], 'line_no': no}
            blocks.append(cur)
            continue
        if cur is None:
            if line.strip():
                raise ValueError(f'line {no}: text before the first block')
            continue
        if line.strip():
            cur['lines'].append(line.strip())
    return blocks


def parse_inline(text, numbers=None):
    """Runs as (text, bold, italic, vert) with vert in (None, 'superscript', 'subscript');
    a run text '\\t' is a tab."""
    runs, bold, italic, vert = [], False, False, None
    stack = []
    buf = []

    def flush():
        if buf:
            runs.append((''.join(buf), bold, italic, vert))
            buf.clear()

    i = 0
    while i < len(text):
        if text.startswith('\\t', i):
            flush()
            runs.append(('\t', bold, italic, vert))
            i += 2
            continue
        c = text[i]
        if c == '\\' and i + 1 < len(text):
            buf.append(text[i + 1])
            i += 2
            continue
        if text.startswith('***', i):
            flush(); bold = not bold; italic = not italic; i += 3; continue
        if text.startswith('**', i):
            flush(); bold = not bold; i += 2; continue
        if c == '*':
            flush(); italic = not italic; i += 1; continue
        if text.startswith('^{', i) or text.startswith('_{', i):
            flush(); stack.append(vert)
            vert = 'superscript' if c == '^' else 'subscript'
            i += 2
            continue
        m = re.match(r'\{(v|vt):([A-Za-z0-9-]+)\}', text[i:])
        if m:
            if numbers is None:
                buf.append(m.group(0))
            else:
                key = m.group(2)
                if key not in numbers:
                    raise KeyError(f'no number named {key!r}')
                v = numbers[key]
                buf.append(trim(v) if m.group(1) == 'vt' else v)
            i += m.end()
            continue
        if c == '}' and stack:
            flush(); vert = stack.pop(); i += 1; continue
        buf.append(c)
        i += 1
    flush()
    if bold or italic or stack:
        raise ValueError(f'unclosed markup in: {text[:80]}')
    return runs


def escape(text):
    out = []
    for c in text:
        if c in '\\*^_{}|':
            out.append('\\' + c)
        elif c == '\t':
            out.append('\\t')
        else:
            out.append(c)
    return ''.join(out)


def split_cells(line):
    """Cells of a table row, split on unescaped ' | '."""
    cells, buf, i = [], [], 0
    while i < len(line):
        if line[i] == '\\' and i + 1 < len(line):
            buf.append(line[i:i + 2]); i += 2; continue
        if line.startswith(' | ', i):
            cells.append(''.join(buf)); buf = []; i += 3; continue
        buf.append(line[i]); i += 1
    cells.append(''.join(buf))
    return cells
