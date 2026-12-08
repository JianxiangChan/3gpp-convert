#!/usr/bin/env python3
"""Render every image carrier in a docx to <outdir>/<md5>.png, in parallel.

Covers OLE (Equation and Visio/Word.Picture), w:pict and w:drawing.  Used by
batch mode to prepare visual-review sheets without spawning one PowerShell
per image serially.

Usage:
  python -I render_src.py <docx> <outdir> [workers] [--only queue.csv]

--only reads a CSV whose first column is an image md5; only those are rendered.
Existing PNGs are skipped (cache), so re-running is cheap.
"""
import os, sys, io, csv, hashlib, zipfile, subprocess
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except AttributeError:
    pass

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx2md import wmf_to_png

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
V = '{urn:schemas-microsoft-com:vml}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
O = '{urn:schemas-microsoft-com:office:office}'


def iter_images(docx):
    """Yield one dict per unique image md5: kind, md5, data, ext, context, size."""
    z = zipfile.ZipFile(docx)
    rels = {x.get('Id'): x.get('Target') or ''
            for x in ET.fromstring(z.read('word/_rels/document.xml.rels'))}
    body = ET.fromstring(z.read('word/document.xml')).find(W + 'body')
    seen = set()

    def emit(rid, kind, ctx, size=None, prog=''):
        tgt = rels.get(rid)
        if not tgt:
            return
        try:
            data = z.read('word/' + tgt.lstrip('/'))
        except KeyError:
            return
        md5 = hashlib.md5(data).hexdigest()
        if md5 in seen:
            return
        seen.add(md5)
        yield {'kind': kind, 'md5': md5, 'data': data,
               'ext': os.path.splitext(tgt)[1].lower(),
               'target': tgt, 'context': ctx, 'size': size, 'progid': prog}

    for p in body.iter(W + 'p'):
        ctx = ''.join(t.text or '' for t in p.iter(W + 't')).strip()
        for o in p.iter(W + 'object'):
            im = o.find('.//' + V + 'imagedata')
            if im is None:
                continue
            ole = o.find('.//' + O + 'OLEObject')
            prog = (ole.get('ProgID') or '') if ole is not None else ''
            yield from emit(im.get(R + 'id'), 'ole', ctx, prog=prog)
        for o in p.iter(W + 'pict'):
            im = o.find('.//' + V + 'imagedata')
            if im is None:
                continue
            yield from emit(im.get(R + 'id'), 'pict', ctx)
        for o in p.iter(W + 'drawing'):
            b = o.find('.//' + A + 'blip')
            if b is None:
                continue
            ext = o.find('.//' + WP + 'extent')
            size = (int(ext.get('cx') or 0), int(ext.get('cy') or 0)) if ext is not None else (0, 0)
            yield from emit(b.get(R + 'embed'), 'drawing', ctx, size=size)


def render_one(item, outdir, tmpdir):
    dst = os.path.join(outdir, item['md5'] + '.png')
    if os.path.exists(dst) and os.path.getsize(dst) > 0:
        return item['md5'], True, 'cached'
    ext = item['ext']
    if ext in ('.png', '.jpg', '.jpeg', '.gif', '.bmp'):
        with open(dst, 'wb') as f:
            f.write(item['data'])
        return item['md5'], True, 'copied'
    if ext not in ('.wmf', '.emf'):
        return item['md5'], False, 'ext:%s' % ext
    src = os.path.join(tmpdir, item['md5'] + ext)
    with open(src, 'wb') as f:
        f.write(item['data'])
    ok = False
    for scale in (2, 1):
        ok = wmf_to_png(src, dst, scale=scale)
        if ok:
            break
    try:
        os.remove(src)
    except OSError:
        pass
    return item['md5'], ok, 'wmf' if ok else 'render-failed'


def main():
    docx, outdir = sys.argv[1], sys.argv[2]
    args = sys.argv[3:]
    workers = 8
    only = None
    if args and args[0].isdigit():
        workers = int(args[0]); args = args[1:]
    if '--only' in args:
        only = set()
        with open(args[args.index('--only') + 1], encoding='utf-8-sig', newline='') as f:
            for row in csv.reader(f):
                if row and not row[0].startswith('#'):
                    only.add(row[0].strip().lower())
    tmpdir = os.path.join(outdir, '_tmp')
    os.makedirs(outdir, exist_ok=True)
    os.makedirs(tmpdir, exist_ok=True)
    items = [it for it in iter_images(docx)
             if only is None or it['md5'] in only]
    ok = 0
    fails = []
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = [ex.submit(render_one, it, outdir, tmpdir) for it in items]
        for fu in as_completed(futs):
            md5, good, why = fu.result()
            if good:
                ok += 1
            else:
                fails.append((md5, why))
    print('rendered %d/%d failures=%d' % (ok, len(items), len(fails)))
    for m, w in fails[:10]:
        print('FAIL', m, w)


if __name__ == '__main__':
    main()
