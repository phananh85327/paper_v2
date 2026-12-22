#!/usr/bin/env python
"""Draw Figure 1, the two-stage pipeline, as icisn2027/figures/fig1.svg and fig1.png.

The boxes and colours follow the figure in the teacher's Vietnamese version, with English labels
and the two stages marked. Word 2016 and later show the SVG, so the figure stays sharp at any
size. The PNG (1200 dpi) sits in the same Word file for older programs. Letters are drawn as
outlines, so no font is needed to show the figure. The two counts come from the numbers files.

    python icisn2027/tools/make_figure1.py --numbers numbers.tex numbers_check.tex numbers_v3.tex

Needs fonttools and Pillow, and Liberation Sans or Arial. Only needed when the figure changes:
build_docx.py uses the two files as they are.
"""

import argparse
import os
import sys

from fontTools.pens.svgPathPen import SVGPathPen
from fontTools.pens.transformPen import TransformPen
from fontTools.ttLib import TTFont
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docxsrc import load_numbers  # noqa: E402

# Liberation Sans, or Arial, which has the same letter widths, on Windows and macOS
FONTS = [('/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf', '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf'),
         ('C:/Windows/Fonts/arial.ttf', 'C:/Windows/Fonts/arialbd.ttf'),
         ('/System/Library/Fonts/Supplemental/Arial.ttf', '/System/Library/Fonts/Supplemental/Arial Bold.ttf')]
FONT = next((pair for pair in FONTS if all(map(os.path.isfile, pair))), None)
LINE, FILL, TEXT = '#283C52', '#F0F4F8', '#172535'
WIDTH = 345.8           # the text width of the page (12.2 cm), in points
TITLE, SMALL = 7.5, 7   # letter sizes in points; Springer asks for at least 6
DPI, OVER = 1200, 2     # resolution of the PNG, and the factor it is drawn larger for smooth edges


class Canvas:
    """Draws every shape twice: as SVG elements and on a Pillow image."""

    def __init__(self, width, height):
        self.w, self.h, self.svg = width, height, []
        self.k = DPI * OVER / 72
        self.im = Image.new('RGB', (round(width * self.k), round(height * self.k)), 'white')
        self.draw = ImageDraw.Draw(self.im)
        self.fonts = {b: TTFont(FONT[b]) for b in (False, True)}

    def text_width(self, text, size, bold=False):
        font = self.fonts[bold]
        cmap, hmtx = font.getBestCmap(), font['hmtx']
        return sum(hmtx[cmap[ord(c)]][0] for c in text) * size / font['head'].unitsPerEm

    def text(self, cx, baseline, text, size, bold=False):
        font = self.fonts[bold]
        cmap, hmtx, glyphs = font.getBestCmap(), font['hmtx'], font.getGlyphSet()
        s = size / font['head'].unitsPerEm
        x = left = cx - self.text_width(text, size, bold) / 2
        pen = SVGPathPen(glyphs, ntos=lambda v: f'{v:.2f}'.rstrip('0').rstrip('.'))
        for c in text:
            name = cmap[ord(c)]
            glyphs[name].draw(TransformPen(pen, (s, 0, 0, -s, x, baseline)))
            x += hmtx[name][0] * s
        self.svg.append(f'<path fill="{TEXT}" d="{pen.getCommands()}"/>')
        face = ImageFont.truetype(FONT[bold], round(size * self.k))
        self.draw.text((left * self.k, baseline * self.k), text, fill=TEXT, font=face, anchor='ls')

    def box(self, x, y, w, h, radius=3, line=0.9):
        self.svg.append(f'<rect x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" rx="{radius}" '
                        f'fill="{FILL}" stroke="{LINE}" stroke-width="{line}"/>')
        o, k = line / 2, self.k  # Pillow draws the outline inside the box, SVG on its edge
        self.draw.rounded_rectangle(((x - o) * k, (y - o) * k, (x + w + o) * k, (y + h + o) * k),
                                    (radius + o) * k, fill=FILL, outline=LINE, width=round(line * k))

    def lines(self, points, line=1.0):
        d = 'M' + ' L'.join(f'{x:.2f} {y:.2f}' for x, y in points)
        self.svg.append(f'<path fill="none" stroke="{LINE}" stroke-width="{line}" d="{d}"/>')
        o, k = line / 2, self.k
        for (x1, y1), (x2, y2) in zip(points, points[1:]):  # every segment is horizontal or vertical
            self.draw.rectangle(((min(x1, x2) - (o if x1 == x2 else 0)) * k, (min(y1, y2) - (o if y1 == y2 else 0)) * k,
                                 (max(x1, x2) + (o if x1 == x2 else 0)) * k, (max(y1, y2) + (o if y1 == y2 else 0)) * k),
                                fill=LINE)
        for x, y in points[1:-1]:                           # square corners, as in the SVG
            self.draw.rectangle(((x - o) * k, (y - o) * k, (x + o) * k, (y + o) * k), fill=LINE)

    def arrow(self, points, head=5, half=2.6):
        x, y = points[-1]
        self.lines(points[:-1] + [(x - head + 0.5, y)])
        tip = [(x, y), (x - head, y - half), (x - head, y + half)]
        self.svg.append(f'<polygon fill="{LINE}" points="' + ' '.join(f'{a:.2f},{b:.2f}' for a, b in tip) + '"/>')
        self.draw.polygon([(a * self.k, b * self.k) for a, b in tip], fill=LINE)

    def save(self, stem, title):
        cm = 2.54 / 72
        edges = self.im.crop((0, 0, 1, self.im.height)), self.im.crop((self.im.width - 1, 0, self.im.width, self.im.height))
        if any(e.getextrema() != ((255, 255),) * 3 for e in edges):
            sys.exit('something in the figure runs over its left or right edge')
        with open(stem + '.svg', 'w', encoding='utf-8') as fh:
            fh.write(f'<svg xmlns="http://www.w3.org/2000/svg" width="{self.w * cm:.3f}cm" height="{self.h * cm:.3f}cm" '
                     f'viewBox="0 0 {self.w:.2f} {self.h:.2f}">\n<title>{title}</title>\n' + '\n'.join(self.svg) + '\n</svg>\n')
        small = self.im.resize((self.im.width // OVER, self.im.height // OVER), Image.LANCZOS)
        small.quantize(64).save(stem + '.png', dpi=(DPI, DPI), optimize=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--numbers', nargs='+', required=True)
    ap.add_argument('--out', default=os.path.join(HERE, '..', 'figures', 'fig1'), help='path without extension')
    args = ap.parse_args()
    if not FONT:
        sys.exit('Liberation Sans or Arial is needed to draw the figure')
    v = load_numbers(args.numbers)

    top, tall, low, gap = 14, 38, 28, 8                      # stage labels, box heights, gap of the models
    mid = top + low + gap / 2                                # the axis of the first three boxes
    height = top + 2 * low + gap + 12
    c = Canvas(WIDTH, height)
    chain = [('Training graph', ['Amazon-Meta']),
             ('LMSPS search', [f'{v["search-cands"]} candidate', 'meta-paths']),
             ('Meta-path sets', [f'{v["search-runs"]} runs combined', 'per set size'])]
    models = [('HAN', 'meta-path graphs and attention'), ('metapath2vec', 'random walks and skip-gram')]

    pad, edge = 5.5, 0.6
    need = lambda title, small: 2 * pad + max([c.text_width(title, TITLE, True)] + [c.text_width(s, SMALL) for s in small])
    wide = [need(t, s) for t, s in chain]
    model_w = max(need(t, [s]) for t, s in models)
    space = (WIDTH - 2 * edge - sum(wide) - model_w) / len(chain)

    x, left, right = edge, [], []
    for (title, small), w in zip(chain, wide):
        c.box(x, mid - tall / 2, w, tall)
        n = len(small)
        base = mid - (n * 9 + 9) / 2 + 7
        c.text(x + w / 2, base, title, TITLE, bold=True)
        for i, s in enumerate(small, 1):
            c.text(x + w / 2, base + 9 * i + 0.5, s, SMALL)
        left.append(x)
        right.append(x + w)
        x += w + space
    mx = x                                                   # the left edge of the two models
    for i in range(len(chain) - 1):
        c.arrow([(right[i] + 0.45, mid), (left[i + 1] - 0.45, mid)])
    for i, (title, small) in enumerate(models):
        y = top + i * (low + gap)
        c.box(mx, y, model_w, low)
        c.text(mx + model_w / 2, y + 11.5, title, TITLE, bold=True)
        c.text(mx + model_w / 2, y + 21.5, small, SMALL)
    turn, y1, y2 = right[-1] + space * 0.42, top + low / 2, top + low + gap + low / 2
    c.lines([(right[-1] + 0.45, mid), (turn, mid)])           # one line that splits towards the two models
    c.lines([(turn + 1, y1), (turn, y1), (turn, y2), (turn + 1, y2)])
    for y in (y1, y2):
        c.arrow([(turn + 0.5, y), (mx - 0.45, y)])
    c.text(mx + model_w / 2, height - 2.6, 'Both rank products for each user', SMALL)
    for a, b, label in ((left[1], right[-1], 'Stage 1: meta-path search'), (mx, mx + model_w, 'Stage 2: recommendation')):
        c.text((a + b) / 2, 6.6, label, SMALL, bold=True)
        c.lines([(a, 9.6), (b, 9.6)], line=0.6)

    stem = os.path.normpath(args.out)
    os.makedirs(os.path.dirname(stem), exist_ok=True)
    c.save(stem, 'Two-stage pipeline of LMSPS with HAN and metapath2vec')
    print(f'{stem}.svg and .png: {WIDTH * 2.54 / 72:.2f} x {height * 2.54 / 72:.2f} cm, letters {SMALL}-{TITLE} pt, '
          f'{space:.1f} pt between boxes')


if __name__ == '__main__':
    main()
