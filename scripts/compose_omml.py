#!/usr/bin/env python3
"""Compose OMML comparison images: source-PDF crop (SRC) vs LaTeX render (OUT).

Reads  <work>/eq_work/omml_pairs/locate.json      (from omml_pairs.py)
       <work>/eq_work/omml_pairs/render/<id>.png  (from eqrender/render_batch.js)
Writes <work>/eq_work/omml_pairs/<id>.png + manifest.csv

Usage:
  python -I compose_omml.py <work>
"""
import sys, os, json, csv
import pymupdf as fitz
from PIL import Image, ImageDraw, ImageFont

W = sys.argv[1]
EQ = os.path.join(W, 'eq_work')
OUT = os.path.join(EQ, 'omml_pairs')
loc = json.load(open(os.path.join(OUT, 'locate.json'), encoding='utf-8'))
if not os.path.exists(os.path.join(W, 'source.pdf')):
    sys.exit('missing %s/source.pdf (export it with doc2pdf.ps1)' % W)
pdf = fitz.open(os.path.join(W, 'source.pdf'))

def font(sz, bold=False):
    p = r'C:\Windows\Fonts\arialbd.ttf' if bold else r'C:\Windows\Fonts\arial.ttf'
    try:
        return ImageFont.truetype(p, sz)
    except OSError:
        return ImageFont.load_default()

F = font(14)
FB = font(15, True)

def open_rgb(p):
    im = Image.open(p)
    im.load()
    if im.mode in ('RGBA', 'LA', 'P'):
        bg = Image.new('RGB', im.size, 'white')
        im = im.convert('RGBA')
        bg.paste(im, mask=im.split()[-1])
        return bg
    return im.convert('RGB')

def fit(im, bw, bh):
    w, h = im.size
    s = min(bw / max(w, 1), bh / max(h, 1), 1.0)
    return im.resize((max(1, int(w * s)), max(1, int(h * s))), Image.LANCZOS)

import re

def is_blank_latex(tex):
    """True when the LaTeX carries no visible content: '' or whitespace-only
    markup such as '\\mathrm{\\ }' produced by a space-only OMML run."""
    t = (tex or '').strip()
    if not t:
        return True
    t = re.sub(r'\\mathrm\s*', '', t)
    t = re.sub(r'\\[ ,;:!]', '', t)
    t = re.sub(r'[{}$\s]', '', t)
    return not t

man = []
skipped_empty = 0
for it in loc:
    oid, page = it['id'], it['page']
    # OMML that converts to empty LaTeX (e.g. an equation holding only a
    # space) has nothing to verify and no render to pair with -- skip it.
    if is_blank_latex(it.get('latex')):
        skipped_empty += 1
        continue
    if page and it['crop']:
        pg = pdf[page - 1]
        r = fitz.Rect(it['crop'])
        pix = pg.get_pixmap(clip=r, matrix=fitz.Matrix(2.2, 2.2))
        tmp = os.path.join(OUT, '_src_%s.png' % oid)
        pix.save(tmp)
        src = open_rgb(tmp)
        os.remove(tmp)
    else:
        src = Image.new('RGB', (1200, 120), 'white')
        ImageDraw.Draw(src).text((10, 40), 'SOURCE NOT LOCATED (page %s)' % page,
                                 fill=(180, 0, 0), font=F)
    render = os.path.join(OUT, 'render', oid + '.png')
    if not os.path.exists(render):
        sys.exit('missing %s; run eqrender/render_batch.js on items.json' % render)
    out = open_rgb(render)
    Wp = 1400
    s = fit(src, Wp, 760)
    t = fit(out, Wp, 280)
    ctx = it.get('context', '')
    hdr = 52
    H = hdr + s.size[1] + 14 + 24 + t.size[1] + 16
    canvas = Image.new('RGB', (Wp, H), 'white')
    d = ImageDraw.Draw(canvas)
    d.text((8, 4), '%s  page %s  SRC (source PDF)  |  OUT (LaTeX)' % (oid, page),
           fill=(0, 0, 0), font=FB)
    if ctx:
        d.text((8, 24), ctx[:110].replace('\n', ' '), fill=(90, 90, 90), font=F)
    canvas.paste(s, ((Wp - s.size[0]) // 2, hdr))
    y = hdr + s.size[1] + 14
    d.text((8, y), 'OUT  LaTeX render', fill=(90, 90, 90), font=F)
    canvas.paste(t, ((Wp - t.size[0]) // 2, y + 22))
    fn = os.path.join(OUT, oid + '.png')
    canvas.save(fn)
    man.append({'id': oid, 'page': page, 'context': ctx[:120],
                'image': fn, 'latex': it['latex']})

with open(os.path.join(OUT, 'manifest.csv'), 'w', encoding='utf-8', newline='') as f:
    w = csv.DictWriter(f, fieldnames=['id', 'page', 'context', 'image', 'latex'])
    w.writeheader()
    w.writerows(man)
print('composed', len(man), '->', OUT)
