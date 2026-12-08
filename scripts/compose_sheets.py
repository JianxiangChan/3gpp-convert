#!/usr/bin/env python3
"""Compose batch visual-review sheets from a corpus review queue.

Inputs (under <corpus>):
  review_queue.csv          id,kind,md5,latex,context,docx
  src_render/<md5>.png      source renders (render_src.py)
  tex_render/<md5>.png      LaTeX renders (eqrender/render_batch.js)
Outputs (under <corpus>/sheets):
  sheet_XXX.png / sheet_XXX.csv     mtef (10/sheet), image (4/sheet), figure (6/sheet)
  hard/<md5>.png                    long mtef formulas, SRC over OUT
  manifest.csv

Usage:
  python -I compose_sheets.py <corpus> [--per-sheet 10]
"""
import os, sys, csv, json, argparse
from PIL import Image, ImageDraw, ImageFont

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except AttributeError:
    pass

W = 1400
WHITE = 'white'
GREY = (90, 90, 90)
LINE = (200, 200, 200)


def font(sz, bold=False):
    p = r'C:\Windows\Fonts\arialbd.ttf' if bold else r'C:\Windows\Fonts\arial.ttf'
    try:
        return ImageFont.truetype(p, sz)
    except OSError:
        return ImageFont.load_default()


F_LABEL = font(15)
F_SMALL = font(11)
F_HEAD = font(15, True)


def open_rgb(p):
    try:
        im = Image.open(p)
        im.load()
        if im.mode in ('RGBA', 'LA', 'P'):
            bg = Image.new('RGB', im.size, WHITE)
            im = im.convert('RGBA')
            bg.paste(im, mask=im.split()[-1])
            return bg
        return im.convert('RGB')
    except Exception:
        return None


def fit(im, bw, bh):
    w, h = im.size
    s = min(bw / max(w, 1), bh / max(h, 1), 1.0)
    return im.resize((max(1, int(w * s)), max(1, int(h * s))), Image.LANCZOS)


def load_queue(corpus):
    rows = []
    with open(os.path.join(corpus, 'review_queue.csv'), encoding='utf-8-sig', newline='') as f:
        for r in csv.DictReader(f):
            rows.append(r)
    return rows


def compose_mtef(corpus, rows, per):
    src = os.path.join(corpus, 'src_render')
    tex = os.path.join(corpus, 'tex_render')
    out = os.path.join(corpus, 'sheets')
    hard_dir = os.path.join(out, 'hard')
    os.makedirs(hard_dir, exist_ok=True)
    soft, hard, missing = [], [], []
    for r in rows:
        md5 = r['md5'].lower()
        sp = os.path.join(src, md5 + '.png')
        tp = os.path.join(tex, md5 + '.png')
        if not (os.path.exists(sp) and os.path.getsize(sp) > 0 and
                os.path.exists(tp) and os.path.getsize(tp) > 0):
            missing.append(md5)
            continue
        si, ti = open_rgb(sp), open_rgb(tp)
        if si is None or ti is None:
            missing.append(md5)
            continue
        aspect = si.size[0] / max(si.size[1], 1)
        (hard if (aspect > 12 or len(r.get('latex') or '') > 120) else soft).append((r, si, ti))

    manifest = []
    # hard: individual stacked pair
    for i, (r, si, ti) in enumerate(hard, 1):
        md5 = r['md5'].lower()
        Wp = min(1900, max(si.size[0], ti.size[0], 600))
        gap, lab = 10, 26
        hs = fit(si, Wp, 450)
        ht = fit(ti, Wp, 450)
        H = lab + hs.size[1] + gap + lab + ht.size[1] + 20
        canvas = Image.new('RGB', (Wp, H), WHITE)
        d = ImageDraw.Draw(canvas)
        d.text((6, 4), 'SRC  %s  %s' % (r['id'], md5[:12]), fill=GREY, font=F_HEAD)
        canvas.paste(hs, ((Wp - hs.size[0]) // 2, lab))
        y = lab + hs.size[1] + gap
        d.text((6, y), 'OUT  %s' % r['id'], fill=GREY, font=F_HEAD)
        canvas.paste(ht, ((Wp - ht.size[0]) // 2, y + lab))
        fn = os.path.join(hard_dir, md5 + '.png')
        canvas.save(fn)
        manifest.append({'kind': 'hard', 'id': r['id'], 'image': fn,
                         'csv': '', 'count': 1})

    # soft sheets
    LBL, CELL, GAP, HDR, ROW_H = 200, 590, 8, 34, 118
    Wp = LBL + 2 * CELL + 3 * GAP
    for si_idx in range(0, len(soft), per):
        batch = soft[si_idx:si_idx + per]
        H = HDR + len(batch) * ROW_H + GAP
        canvas = Image.new('RGB', (Wp, H), WHITE)
        d = ImageDraw.Draw(canvas)
        sid = len([m for m in manifest if m['kind'] == 'mtef']) + 1
        d.text((8, 8), 'Sheet M%03d   SRC (source)  |  OUT (LaTeX)' % sid,
               fill=(0, 0, 0), font=F_HEAD)
        d.line([(0, HDR), (Wp, HDR)], fill=LINE)
        items = []
        for j, (r, si, ti) in enumerate(batch):
            y = HDR + j * ROW_H
            d.text((8, y + 6), '%s  %s' % (r['id'], r['md5'][:12]),
                   fill=(0, 0, 0), font=F_LABEL)
            d.text((8, y + 26), 'len=%d' % len(r.get('latex') or ''), fill=GREY, font=F_SMALL)
            s = fit(si, CELL - 6, ROW_H - 12)
            t = fit(ti, CELL - 6, ROW_H - 12)
            x1 = LBL + GAP
            canvas.paste(s, (x1 + (CELL - s.size[0]) // 2, y + (ROW_H - s.size[1]) // 2))
            x2 = LBL + CELL + 2 * GAP
            canvas.paste(t, (x2 + (CELL - t.size[0]) // 2, y + (ROW_H - t.size[1]) // 2))
            d.line([(LBL + CELL + GAP // 2, y), (LBL + CELL + GAP // 2, y + ROW_H)], fill=LINE)
            d.line([(0, y + ROW_H), (Wp, y + ROW_H)], fill=LINE)
            items.append(r)
        fn = os.path.join(out, 'sheet_%03d.png' % sid)
        canvas.save(fn)
        csvp = os.path.join(out, 'sheet_%03d.csv' % sid)
        with open(csvp, 'w', encoding='utf-8', newline='') as f:
            w = csv.writer(f)
            w.writerow(['id', 'kind', 'md5', 'latex', 'context'])
            for r in items:
                w.writerow([r['id'], 'mtef', r['md5'], r.get('latex', ''), r.get('context', '')])
        manifest.append({'kind': 'mtef', 'id': 'M%03d' % sid, 'image': fn,
                         'csv': csvp, 'count': len(items)})
    return manifest, missing


def compose_images(corpus, rows, per, kind):
    src = os.path.join(corpus, 'src_render')
    out = os.path.join(corpus, 'sheets')
    manifest = []
    missing = []
    good = []
    for r in rows:
        md5 = r['md5'].lower()
        sp = os.path.join(src, md5 + '.png')
        im = open_rgb(sp) if os.path.exists(sp) else None
        if im is None:
            missing.append(md5)
        else:
            good.append((r, im))
    HDR, LBL, GAP = 34, 26, 8
    ROW_H = 330 if kind == 'image' else 230
    for si_idx in range(0, len(good), per):
        batch = good[si_idx:si_idx + per]
        H = HDR + len(batch) * ROW_H + GAP
        canvas = Image.new('RGB', (W, H), WHITE)
        d = ImageDraw.Draw(canvas)
        sid = len([m for m in manifest if m['kind'] == kind]) + 1
        prefix = 'T' if kind == 'image' else 'F'
        title = 'TRANSCRIBE' if kind == 'image' else 'FIGURES'
        d.text((8, 8), 'Sheet %s%03d   %s - source only' % (prefix, sid, title),
               fill=(0, 0, 0), font=F_HEAD)
        d.line([(0, HDR), (W, HDR)], fill=LINE)
        items = []
        for j, (r, im) in enumerate(batch):
            y = HDR + j * ROW_H
            d.text((8, y + 4), '%s   %s' % (r['id'], (r.get('context') or '')[:90]),
                   fill=(0, 0, 0), font=F_LABEL)
            s = fit(im, W - LBL - GAP, ROW_H - LBL)
            canvas.paste(s, (LBL, y + 22))
            d.line([(0, y + ROW_H), (W, y + ROW_H)], fill=LINE)
            items.append(r)
        fn = os.path.join(out, 'sheet_%s%03d.png' % (prefix.lower(), sid))
        canvas.save(fn)
        csvp = os.path.join(out, 'sheet_%s%03d.csv' % (prefix.lower(), sid))
        with open(csvp, 'w', encoding='utf-8', newline='') as f:
            w = csv.writer(f)
            w.writerow(['id', 'kind', 'md5', 'latex', 'context'])
            for r in items:
                w.writerow([r['id'], kind, r['md5'], r.get('latex', ''), r.get('context', '')])
        manifest.append({'kind': kind, 'id': '%s%03d' % (prefix, sid), 'image': fn,
                         'csv': csvp, 'count': len(items)})
    return manifest, missing


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('corpus')
    ap.add_argument('--per-sheet', type=int, default=10)
    args = ap.parse_args()
    corpus = args.corpus
    os.makedirs(os.path.join(corpus, 'sheets'), exist_ok=True)
    rows = load_queue(corpus)
    mtef = [r for r in rows if r['kind'] == 'mtef']
    imgs = [r for r in rows if r['kind'] == 'image']
    figs = [r for r in rows if r['kind'] == 'figure']
    man = []
    m1, miss1 = compose_mtef(corpus, mtef, args.per_sheet)
    m2, miss2 = compose_images(corpus, imgs, 4, 'image')
    m3, miss3 = compose_images(corpus, figs, 6, 'figure')
    man = m1 + m2 + m3
    with open(os.path.join(corpus, 'sheets', 'manifest.csv'), 'w',
              encoding='utf-8', newline='') as f:
        w = csv.DictWriter(f, fieldnames=['kind', 'id', 'image', 'csv', 'count'])
        w.writeheader()
        w.writerows(man)
    print('mtef=%d sheets=%d missing=%d' % (len(mtef), len(m1), len(miss1)))
    print('image=%d sheets=%d missing=%d' % (len(imgs), len(m2), len(miss2)))
    print('figure=%d sheets=%d missing=%d' % (len(figs), len(m3), len(miss3)))
    print('manifest ->', os.path.join(corpus, 'sheets', 'manifest.csv'))


if __name__ == '__main__':
    main()
