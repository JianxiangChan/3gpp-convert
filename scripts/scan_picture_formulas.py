#!/usr/bin/env python3
"""Scan converted documents for picture-only formulas.

Some 3GPP formulas are pasted as plain WMF/EMF pictures (no Equation OLE, no
OMML).  The batch classifier treats large pictures as figures, so these never
reach a formula transcriber.  This script finds them among the images that the
converted Markdown actually references, and prepares contact sheets for visual
classification (formula / table / figure / blank) by an agent.

It never calls an LLM and never edits the .md or equations.csv.

Usage:
  python -I scan_picture_formulas.py <root> [--out <dir>] [--per-sheet 6]
         [--colored-max 0.01] [--ink-max 0.45]

Outputs (under <root>/corpus/picture_scan by default):
  candidates.csv          source_md5,doc,media,width,height,colored,nonwhite
  sheets/sheet_XXX.png    contact sheets, 6 candidates per sheet
  sheets/sheet_XXX.csv    source_md5,doc,media  (row order = sheet order)
  assignments/assign_XXX.json
  summary.json
"""
import os, sys, csv, json, hashlib, tempfile, shutil, argparse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except AttributeError:
    pass
import numpy as np
from PIL import Image, ImageDraw, ImageFont
import docx2md as D

TOOLS = os.path.dirname(os.path.abspath(__file__))


def log(msg):
    print(msg, flush=True)


def load_eqmap(path):
    # dict (not set): docx2md.Conv calls eqmap.get(); the value is irrelevant
    m = {}
    with open(path, encoding='utf-8-sig', newline='') as f:
        for r in csv.reader(f):
            if len(r) >= 2 and r[0].strip() and not r[0].startswith('#'):
                m[r[0].strip().lower()] = '1'
    return m


def media_source_map(docx, eqmap):
    """media filename -> source image md5, by instrumenting docx2md's emitter."""
    tmp = tempfile.mkdtemp(prefix='picscan_')
    try:
        out = os.path.join(tmp, 'x.md')
        orig = D.Conv.emit_image
        pairs = []

        def patched(self, rid):
            tgt = self.rels.get(rid, ('', ''))[0]
            try:
                data = self.z.read('word/' + tgt.lstrip('/'))
            except Exception:
                data = b''
            md5 = hashlib.md5(data).hexdigest() if data else ''
            link = orig(self, rid)
            name = ''
            if '](' in link:
                name = os.path.basename(link.split('](', 1)[1].rstrip(')'))
            if name:
                pairs.append((name, md5))
            return link

        D.Conv.emit_image = patched
        try:
            c = D.Conv(docx, out, eqmap)
            c.run_all(out)
        finally:
            D.Conv.emit_image = orig
        return dict(pairs)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def stats(path):
    im = Image.open(path).convert('RGB')
    small = np.asarray(im.resize((200, 200)))
    mx = small.max(axis=2).astype(int)
    mn = small.min(axis=2).astype(int)
    colored = float(((mx - mn) > 30).mean())
    white = float((small.min(axis=2) > 240).mean())
    return im.width, im.height, colored, 1.0 - white


def compose_sheets(cands, outdir, per):
    sheetdir = os.path.join(outdir, 'sheets')
    os.makedirs(sheetdir, exist_ok=True)
    try:
        font = ImageFont.truetype(r'C:\Windows\Fonts\arial.ttf', 16)
    except OSError:
        font = ImageFont.load_default()
    W, CELLW, ROWH, HDR = 1600, 790, 300, 40
    rows_per_sheet = max(1, (per + 1) // 2)
    manifest = []
    for s in range(0, len(cands), per):
        batch = cands[s:s + per]
        H = HDR + rows_per_sheet * ROWH
        canvas = Image.new('RGB', (W, H), 'white')
        d = ImageDraw.Draw(canvas)
        sid = len(manifest) + 1
        d.text((8, 8), 'Sheet %03d  picture-formula candidates %d-%d'
               % (sid, s + 1, s + len(batch)), fill='black', font=font)
        for j, c in enumerate(batch):
            r, col = j // 2, j % 2
            x, y = 8 + col * CELLW, HDR + r * ROWH
            try:
                im = Image.open(c['path']).convert('RGB')
            except Exception:
                continue
            sc = min((CELLW - 20) / im.width, (ROWH - 40) / im.height, 1.0)
            im = im.resize((max(1, int(im.width * sc)), max(1, int(im.height * sc))),
                           Image.LANCZOS)
            canvas.paste(im, (x, y + 30))
            d.text((x, y + 4), '%s  %s  %s' % (c['md5'][:12], c['doc'], c['media']),
                   fill='black', font=font)
        fn = os.path.join(sheetdir, 'sheet_%03d.png' % sid)
        canvas.save(fn)
        cp = os.path.join(sheetdir, 'sheet_%03d.csv' % sid)
        with open(cp, 'w', encoding='utf-8', newline='') as f:
            w = csv.writer(f)
            w.writerow(['source_md5', 'doc', 'media'])
            for c in batch:
                w.writerow([c['md5'], c['doc'], c['media']])
        manifest.append({'sheet': sid, 'image': fn, 'csv': cp, 'count': len(batch)})
    return manifest


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('root')
    ap.add_argument('--out', default='')
    ap.add_argument('--eq-map', default=os.path.join(TOOLS, 'equations.csv'))
    ap.add_argument('--per-sheet', type=int, default=6)
    ap.add_argument('--colored-max', type=float, default=0.01)
    ap.add_argument('--ink-max', type=float, default=0.45)
    args = ap.parse_args()
    root = os.path.abspath(args.root)
    outdir = args.out or os.path.join(root, 'corpus', 'picture_scan')
    os.makedirs(outdir, exist_ok=True)
    eqmap = load_eqmap(args.eq_map)

    seen = set()
    cands = []
    docs = 0
    for spec in sorted(os.listdir(root)):
        sdir = os.path.join(root, spec)
        if not os.path.isdir(sdir) or spec == 'corpus':
            continue
        for md in sorted(os.listdir(sdir)):
            if not md.endswith('_docx2md.md'):
                continue
            stem = md[:-len('_docx2md.md')]
            docx = os.path.join(sdir, stem + '.docx')
            media = os.path.join(sdir, stem + '_docx2md_media')
            if not (os.path.exists(docx) and os.path.isdir(media)):
                continue
            docs += 1
            smap = media_source_map(docx, eqmap)
            text = open(os.path.join(sdir, md), encoding='utf-8').read()
            import re
            refs = re.findall(r'!\[[^\]]*\]\(([^)]+)\)', text)
            names = {os.path.basename(x) for x in refs}
            for name in sorted(names):
                src_md5 = smap.get(name, '')
                if not src_md5 or src_md5 in eqmap or src_md5 in seen:
                    continue
                p = os.path.join(media, name)
                if not os.path.exists(p):
                    continue
                try:
                    w, h, colored, ink = stats(p)
                except Exception:
                    continue
                if colored <= args.colored_max and 0.01 < ink <= args.ink_max:
                    seen.add(src_md5)
                    cands.append({'md5': src_md5, 'doc': stem, 'media': name,
                                  'path': p, 'width': w, 'height': h,
                                  'colored': round(colored, 4),
                                  'nonwhite': round(ink, 4)})
    cands.sort(key=lambda c: (c['doc'], c['media']))
    with open(os.path.join(outdir, 'candidates.csv'), 'w', encoding='utf-8', newline='') as f:
        w = csv.DictWriter(f, fieldnames=['source_md5', 'doc', 'media', 'width',
                                          'height', 'colored', 'nonwhite'])
        w.writeheader()
        for c in cands:
            w.writerow({'source_md5': c['md5'], 'doc': c['doc'], 'media': c['media'],
                        'width': c['width'], 'height': c['height'],
                        'colored': c['colored'], 'nonwhite': c['nonwhite']})
    # drop sheets from a previous scan; otherwise stale candidates linger
    sheetdir = os.path.join(outdir, 'sheets')
    if os.path.isdir(sheetdir):
        for f in os.listdir(sheetdir):
            if f.startswith('sheet_') and f.lower().endswith(('.png', '.csv')):
                try:
                    os.remove(os.path.join(sheetdir, f))
                except OSError:
                    pass
    manifest = compose_sheets(cands, outdir, max(2, args.per_sheet))
    adir = os.path.join(outdir, 'assignments')
    os.makedirs(adir, exist_ok=True)
    n = 0
    for i in range(0, len(manifest), 8):
        batch = manifest[i:i + 8]
        p = os.path.join(adir, 'assign_%03d.json' % n)
        json.dump({'assignment': 'PIC%03d' % n, 'kind': 'picture_formula',
                   'items': [{'sheet': s['sheet'], 'image': s['image'],
                              'csv': s['csv']} for s in batch]},
                  open(p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        n += 1
    summary = {'root': root, 'docs_scanned': docs, 'candidates': len(cands),
               'sheets': len(manifest), 'assignments': n,
               'by_doc': {d: sum(1 for c in cands if c['doc'] == d)
                          for d in sorted({c['doc'] for c in cands})}}
    json.dump(summary, open(os.path.join(outdir, 'summary.json'), 'w',
                            encoding='utf-8'), ensure_ascii=False, indent=1)
    log(json.dumps(summary, ensure_ascii=False))
    log('output -> %s' % outdir)


if __name__ == '__main__':
    main()
