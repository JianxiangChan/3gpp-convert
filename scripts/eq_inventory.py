#!/usr/bin/env python3
"""Inventory OLE equations in a docx: dedupe by md5, render previews, capture context.

Outputs (under outdir):
  previews/<md5>.png   rendered equation image
  inventory.csv        md5,count,first_para(md-like),preview
Usage:
  python eq_inventory.py input.docx outdir
"""
import os, sys, re, csv, hashlib, zipfile, subprocess, io
import xml.etree.ElementTree as ET
import olefile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx2md import wmf_to_png, _SYMBOL

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
V = '{urn:schemas-microsoft-com:vml}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
O = '{urn:schemas-microsoft-com:office:office}'


def rels(z):
    m = {}
    for r in ET.fromstring(z.read('word/_rels/document.xml.rels')):
        m[r.get('Id')] = r.get('Target') or ''
    return m


def ptext(el):
    out = []
    def walk(e):
        for ch in e:
            if ch.tag == W + 't':
                out.append(ch.text or '')
            elif ch.tag == W + 'tab':
                out.append(' ')
            elif ch.tag == W + 'noBreakHyphen':
                out.append('-')
            else:
                walk(ch)
    walk(el)
    s = ''.join(out)
    return ''.join(_SYMBOL[ord(c) - 0xF020] if 0xF020 <= ord(c) <= 0xF07E else c for c in s)


def main():
    docx, outdir = sys.argv[1], sys.argv[2]
    os.makedirs(outdir, exist_ok=True)
    prev = os.path.join(outdir, 'previews')
    os.makedirs(prev, exist_ok=True)
    z = zipfile.ZipFile(docx)
    rl = rels(z)
    body = ET.fromstring(z.read('word/document.xml')).find(W + 'body')

    seen = {}
    order = []
    n = 0
    for p in body.iter(W + 'p'):
        ctx = ptext(p)
        for o in p.iter(W + 'object'):
            pro = o.find('.//' + O + 'OLEObject')
            if pro is None:
                continue
            prog = pro.get('ProgID') or ''
            if 'Equation' not in prog:
                # Some Equation 3.0 objects carry a truncated ProgID
                # (observed: "Microsoft").  Detect them by the actual
                # Equation Native stream instead.
                otgt = rl.get(pro.get(R + 'id'))
                if not otgt:
                    continue
                try:
                    ob = z.read('word/' + otgt.lstrip('/'))
                    if not olefile.OleFileIO(io.BytesIO(ob)).exists('Equation Native'):
                        continue
                except Exception:
                    continue
            im = o.find('.//' + V + 'imagedata')
            if im is None:
                continue
            tgt = rl.get(im.get(R + 'id'))
            if not tgt:
                continue
            try:
                data = z.read('word/' + tgt.lstrip('/'))
            except KeyError:
                continue
            md5 = hashlib.md5(data).hexdigest()
            n += 1
            if md5 not in seen:
                seen[md5] = {'count': 1, 'ctx': ctx, 'target': tgt, 'data': data}
                order.append(md5)
            else:
                seen[md5]['count'] += 1

    rows = []
    for i, md5 in enumerate(order):
        d = seen[md5]
        ext = os.path.splitext(d['target'])[1].lower()
        png = os.path.join(prev, 'eq%03d_%s.png' % (i, md5[:8]))
        ok = False
        if ext in ('.wmf', '.emf'):
            src = png + ext
            with open(src, 'wb') as f:
                f.write(d['data'])
            # A single failed GDI+ render at scale=3 is often transient or a
            # canvas-size problem; retry smaller before calling it unreadable.
            for scale in (3, 2, 1):
                ok = wmf_to_png(src, png, scale=scale)
                if ok:
                    break
            try:
                os.remove(src)
            except OSError:
                pass
        else:
            with open(png, 'wb') as f:
                f.write(d['data'])
            ok = True
        rows.append({'md5': md5, 'count': d['count'], 'preview': png if ok else '',
                     'context': d['ctx'][:200]})

    with open(os.path.join(outdir, 'inventory.csv'), 'w', encoding='utf-8', newline='') as f:
        w = csv.DictWriter(f, fieldnames=['md5', 'count', 'preview', 'context'])
        w.writeheader()
        w.writerows(rows)
    print('ole=%d unique=%d rendered=%d -> %s' % (
        n, len(order), sum(1 for r in rows if r['preview']), outdir))


if __name__ == '__main__':
    main()
