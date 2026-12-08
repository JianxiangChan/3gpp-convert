#!/usr/bin/env python3
"""Compare MTEF-parsed LaTeX against the existing md5 -> LaTeX mapping table.

This is the regression harness for mtef2latex.py.  It does not modify any
document; it only reports.

Usage:
  python -I mtef_compare.py <docx> [<docx> ...] --eq-map equations.csv \
      --out mtef_report.csv [--show 20]

Exit code 0 always unless a fatal input error occurs; read the report.
"""
import re
import sys
import os
import io
import csv
import zipfile
import hashlib
import argparse
import xml.etree.ElementTree as ET

import olefile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from mtef2latex import parse_mtef, render_sequence, MTEFError

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
O = '{urn:schemas-microsoft-com:office:office}'
V = '{urn:schemas-microsoft-com:vml}'


def load_eq_map(path):
    m = {}
    with open(path, encoding='utf-8-sig', newline='') as f:
        for row in csv.reader(f):
            if len(row) >= 2 and row[0].strip() and not row[0].startswith('#'):
                m[row[0].strip().lower()] = row[1].strip()
    return m


def _strip_style_commands(s):
    """Remove \\mathrm{...}/\\text{...}/\\mathit{...} wrappers, nested-safe."""
    names = ('mathrm', 'text', 'operatorname', 'mathit')
    out = []
    i = 0
    while i < len(s):
        matched = None
        for name in names:
            tok = '\\' + name + '{'
            if s.startswith(tok, i):
                matched = tok
                break
        if matched:
            j = i + len(matched)
            depth = 1
            while j < len(s) and depth:
                if s[j] == '{':
                    depth += 1
                elif s[j] == '}':
                    depth -= 1
                j += 1
            if depth == 0:
                out.append(_strip_style_commands(s[i + len(matched):j - 1]))
                i = j
                continue
        out.append(s[i])
        i += 1
    return ''.join(out)


def canon(s):
    """Semantic comparison form.

    Removes presentation-only differences: whitespace/spacing macros,
    \\left/\\right sizing, style wrappers (\\mathrm/\\text), redundant
    single-token braces, and \\max vs \\mathrm{max}.  It deliberately keeps
    every symbol, letter and its case, so real content differences survive.
    """
    # spacing macros, but not the second half of a \\ row separator
    s = re.sub(r'(?<!\\)\\(?:[,;! ]|quad|qquad)', '', s)
    s = s.replace('~', '')
    s = ''.join(s.split())
    s = re.sub(r'\\left(?![A-Za-z])', '', s)
    s = re.sub(r'\\right(?![A-Za-z])', '', s)
    # style wrappers (nested-safe)
    s = _strip_style_commands(s)
    # function commands -> plain names (then \mathrm{max} == \max)
    for name in ('sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin',
                 'arccos', 'arctan', 'sinh', 'cosh', 'tanh', 'log', 'ln',
                 'lg', 'exp', 'lim', 'max', 'min', 'sup', 'inf', 'det',
                 'dim', 'ker', 'arg', 'deg', 'gcd', 'Pr', 'mod'):
        s = s.replace('\\' + name, name)
    # command aliases
    for a, b in ((r'\leq', r'\le'), (r'\geq', r'\ge'), (r'\neq', r'\ne'),
                 (r'\to', r'\rightarrow'), (r'\ast', '*'),
                 (r'\bmod', 'mod')):
        s = s.replace(a, b)
    # ellipsis variants
    s = s.replace(r'\ldots', '...')
    s = s.replace(r'\cdots', '...')
    # matrix environment variants
    s = s.replace(r'\begin{bmatrix}', r'[\begin{array}')
    s = s.replace(r'\end{bmatrix}', r'\end{array}]')
    s = s.replace(r'\begin{pmatrix}', r'(\begin{array}')
    s = s.replace(r'\end{pmatrix}', r'\end{array})')
    s = s.replace(r'\begin{vmatrix}', r'|\begin{array}')
    s = s.replace(r'\end{vmatrix}', r'\end{array}|')
    s = s.replace(r'\begin{Bmatrix}', r'\{\begin{array}')
    s = s.replace(r'\end{Bmatrix}', r'\end{array}\}')
    s = s.replace(r'\begin{aligned}', r'\begin{array}')
    s = s.replace(r'\end{aligned}', r'\end{array}')
    s = s.replace(r'\begin{cases}', r'\{\begin{array}')
    s = s.replace(r'\end{cases}', r'\end{array}')
    s = s.replace(r'\begin{matrix}', r'\begin{array}')
    s = s.replace(r'\end{matrix}', r'\end{array}')
    s = re.sub(r'\\begin\{array\}\{[^{}]*\}', r'\\begin{array}', s)
    # redundant braces around a single character or a single command
    for _ in range(6):
        s = re.sub(r'\{([^{}])\}', r'\1', s)
        s = re.sub(r'\{(\\(?:[A-Za-z]+))\}', r'\1', s)
    s = s.replace('{}', '')
    # sub/superscript order is not semantically significant
    for _ in range(3):
        s = re.sub(r'\^\{([^{}]*)\}_\{([^{}]*)\}', r'_{\2}^{\1}', s)
    # prime notation: \prime and ' are the same glyph
    s = s.replace(r'\prime\prime\prime', "'''")
    s = s.replace(r'\prime\prime', "''")
    s = s.replace(r'\prime', "'")
    s = re.sub(r"\^('+)", r"\1", s)        # ^' == '
    # trailing punctuation (. from \right.) is not semantic
    s = re.sub(r'\.$', '', s)
    return s


def iter_objects(docx_path):
    """Yield (ole_bytes, image_md5, context) for each equation OLE object."""
    z = zipfile.ZipFile(docx_path)
    rels = {}
    for r in ET.fromstring(z.read('word/_rels/document.xml.rels')):
        rels[r.get('Id')] = r.get('Target') or ''
    body = ET.fromstring(z.read('word/document.xml'))

    def read_target(tgt):
        if not tgt:
            return None
        try:
            return z.read('word/' + tgt.lstrip('/'))
        except KeyError:
            return None

    for o in body.iter(W + 'object'):
        ole = o.find('.//' + O + 'OLEObject')
        im = o.find('.//' + V + 'imagedata')
        if ole is None or im is None:
            continue
        ole_data = read_target(rels.get(ole.get(R + 'id')))
        img_data = read_target(rels.get(im.get(R + 'id')))
        if ole_data is None or img_data is None:
            continue
        prog = (ole.get('ProgID') or '')
        if 'Equation' not in prog:
            # Some Equation 3.0 objects carry a truncated ProgID (observed:
            # "Microsoft").  Accept any OLE object that actually has an
            # Equation Native stream; skip pictures/embedded documents.
            try:
                of = olefile.OleFileIO(io.BytesIO(ole_data))
                if not of.exists('Equation Native'):
                    continue
            except Exception:
                continue
        yield ole_data, hashlib.md5(img_data).hexdigest(), o


def parse_ole(ole_data):
    ole = olefile.OleFileIO(io.BytesIO(ole_data))
    return ole.openstream('Equation Native').read()


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except AttributeError:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', nargs='+')
    ap.add_argument('--eq-map', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--show', type=int, default=20)
    ap.add_argument('--conflicts', default='',
                    help='CSV (md5,decision,...) of adjudicated OLE/display '
                         'conflicts; decision=display becomes status=override')
    args = ap.parse_args(argv)

    overrides = set()
    if args.conflicts and os.path.exists(args.conflicts):
        with open(args.conflicts, encoding='utf-8-sig', newline='') as f:
            for row in csv.DictReader(f):
                if (row.get('decision') or '').strip().lower() == 'display':
                    overrides.add((row.get('md5') or '').strip().lower())

    eqmap = load_eq_map(args.eq_map)
    rows = []
    seen = set()
    counts = {'unique': 0, 'mapped': 0, 'parsed': 0, 'exact': 0,
              'equiv': 0, 'override': 0, 'mismatch': 0, 'nomap': 0,
              'error': 0}
    for docx in args.docx:
        if os.path.basename(docx).startswith('~$'):
            continue
        try:
            objects = list(iter_objects(docx))
        except zipfile.BadZipFile:
            print('WARN skip (not a zip):', docx)
            continue
        for ole_data, md5, _ in objects:
            if md5 in seen:
                continue
            seen.add(md5)
            counts['unique'] += 1
            expected = eqmap.get(md5)
            if expected is not None:
                counts['mapped'] += 1
            try:
                stream = parse_ole(ole_data)
                recs, version = parse_mtef(stream)
                actual = render_sequence(recs)
                counts['parsed'] += 1
                status = 'nomap'
                if expected is not None:
                    if actual == expected:
                        status = 'exact'
                    elif canon(actual) == canon(expected):
                        status = 'equiv'
                    elif md5 in overrides:
                        status = 'override'
                    else:
                        status = 'mismatch'
                    counts[status] += 1
                else:
                    counts['nomap'] += 1
            except Exception as e:                       # noqa: BLE001
                status = 'error'
                actual = '<%s: %s>' % (type(e).__name__, e)
                counts['error'] += 1
            rows.append({'md5': md5, 'status': status,
                         'expected': expected or '', 'actual': actual,
                         'doc': os.path.basename(docx)})

    with open(args.out, 'w', encoding='utf-8', newline='') as f:
        w = csv.DictWriter(f, fieldnames=['md5', 'status', 'expected', 'actual', 'doc'])
        w.writeheader()
        w.writerows(rows)

    print('unique=%(unique)d parsed=%(parsed)d mapped=%(mapped)d '
          'exact=%(exact)d equiv=%(equiv)d override=%(override)d '
          'mismatch=%(mismatch)d nomap=%(nomap)d error=%(error)d' % counts)
    if counts['mapped']:
        print('exact rate over mapped: %.1f%%   exact+equiv: %.1f%%' %
              (100.0 * counts['exact'] / counts['mapped'],
               100.0 * (counts['exact'] + counts['equiv']) / counts['mapped']))

    shown = 0
    for r in rows:
        if r['status'] in ('mismatch', 'error') and shown < args.show:
            print('\n[%s] %s  %s' % (r['status'], r['md5'][:10], r['doc']))
            print('  expected: %s' % r['expected'])
            print('  actual  : %s' % r['actual'])
            shown += 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
