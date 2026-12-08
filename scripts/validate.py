#!/usr/bin/env python3
"""Structural validator: compare a converted Markdown against its source docx.

Gates (all against the source XML, never another converter):
  tables    : count, per-table rows, grid area sum(colspan*rowspan)
  text      : body text similarity (tokens), outside tables
  cells     : concatenated cell text (normalized) equality
  images    : every md image resolves to a local file
  equations : OLE objects all covered by the equation map (if --eq-map given)

Usage:
  python validate.py input.docx out.md [--eq-map eq.csv] [--json validation.json]
Exit code 0 = all gates pass, 1 = at least one failed, 2 = usage error.
"""
import sys, os, re, zipfile, json, html, argparse, difflib

import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
V = '{urn:schemas-microsoft-com:vml}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
O = '{urn:schemas-microsoft-com:office:office}'

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docx2md import _SYMBOL, _SYMBOL_HIGH, sym_text  # font glyph tables + w:sym decoder


def map_pua_char(c):
    o = ord(c)
    if 0xF020 <= o <= 0xF07E:
        return _SYMBOL[o - 0xF020]
    if 0xF0A0 <= o <= 0xF0FF:
        return _SYMBOL_HIGH.get(o - 0xF000, c)
    return c


def norm_text(s, strip_tags=True):
    # Source w:t text has no HTML tags but legitimately contains literal '<'
    # and '>' (3GPP comparisons like "UL frequency < DL frequency").  Only the
    # md side carries tags/entities, so tag stripping is opt-in for md:
    # stripping source text would eat everything between a literal '<' and the
    # next '>' (a whole note span).
    if strip_tags:
        # Word auto-numbering/bullets are materialised by the converter
        # ("- ", "1. ", "a. ") but do not exist in the source w:t text.
        # Drop them at cell/paragraph starts and after <br/> (whitelisted
        # "Word 自动编号/项目符号物化" transform).
        s = re.sub(r'(?i)(^|<br\s*/?>)\s*(?:[-*•]\s+(?=\S)|\d+[.)]\s+(?=\S)|[A-Za-z]{1,4}\.\s+(?=\S))',
                   r'\1', s or '')
        # A <br/> separates content: keep a space so two adjacent formulas do
        # not merge into a "$$" delimiter and swallow the text between them.
        s = re.sub(r'(?i)<br\s*/?>', ' ', s)
        # strip tags BEFORE unescaping: a literal "&lt;" must not become a tag
        s = re.sub(r'<[^>]+>', '', s)
        s = html.unescape(s)
    else:
        s = s or ''
    s = re.sub(r'\$\$.*?\$\$', '', s, flags=re.S)   # display math (may be multi-line)
    s = re.sub(r'\$[^$]*\$', '', s)                 # inline math
    out = []
    for c in s:
        out.append(map_pua_char(c))
    s = ''.join(out)
    return re.sub(r'[\s ]+', '', s)


def map_pua(s):
    return ''.join(map_pua_char(c) for c in (s or ''))


def toks(s):
    return re.findall(r'[A-Za-z0-9_.:/-]+|[^\sA-Za-z0-9_.:/-]', s)


# Materialised Word list markers ("- ", "1. ", "a. ").  Applied to BOTH sides:
# the converter materialises them, and the source sometimes carries the same
# literal marker in w:t, so stripping symmetrically is the only stable rule.
MARKER = re.compile(r'(?i)^\s*(?:[-*•]\s+(?=\S)|\d+[.)]\s+(?=\S)|[A-Za-z]{1,4}\.\s+(?=\S))')


def strip_list_markers(s):
    """Strip a materialised list marker at the start of each <w:br/>-separated
    line.  The converter emits "<br/>- text" for an inline bullet paragraph;
    the source batch text has no marker at all, so both are normalised here."""
    return '\n'.join(MARKER.sub('', line) for line in (s or '').split('\n'))


def _match_count(a, b, cap=60000):
    """Total matched tokens, accelerated by trimming the common prefix/suffix.

    Converted specs are near-identical to their source, so the differing
    middle is normally tiny and SequenceMatcher runs on that only.  For a
    pathological large middle we estimate on a strided sample instead of
    hanging on a quadratic diff (the ratio is then only used for reporting;
    the cells gate itself is exact equality).
    """
    if not a or not b:
        return 0
    n = min(len(a), len(b))
    i = 0
    while i < n and a[i] == b[i]:
        i += 1
    j = 0
    while j < n - i and a[-1 - j] == b[-1 - j]:
        j += 1
    mid_a = a[i:len(a) - j] if j else a[i:]
    mid_b = b[i:len(b) - j] if j else b[i:]
    total = i + j
    if not mid_a or not mid_b:
        return total
    if len(mid_a) + len(mid_b) <= cap:
        sm = difflib.SequenceMatcher(None, mid_a, mid_b, autojunk=False)
        total += sum(bl.size for bl in sm.get_matching_blocks())
        return total
    step = max(1, (len(mid_a) + len(mid_b)) // cap)
    # autojunk for the sample: a huge pathological middle must not allocate a
    # quadratic index (MemoryError on 1MB+ cell strings).
    sm = difflib.SequenceMatcher(None, mid_a[::step], mid_b[::step], autojunk=True)
    matched = sum(bl.size for bl in sm.get_matching_blocks()) * step
    return total + min(matched, len(mid_a), len(mid_b))


def seq_ratio(a, b, allow_full=True):
    if a == b:
        return 1.0
    if not a or not b:
        return 0.0
    n = min(len(a), len(b))
    i = 0
    while i < n and a[i] == b[i]:
        i += 1
    j = 0
    while j < n - i and a[-1 - j] == b[-1 - j]:
        j += 1
    mid_a = a[i:len(a) - j] if j else a[i:]
    mid_b = b[i:len(b) - j] if j else b[i:]
    if len(mid_a) + len(mid_b) <= 60000:
        total = i + j + sum(bl.size for bl in difflib.SequenceMatcher(
            None, mid_a, mid_b, autojunk=False).get_matching_blocks())
        return 2.0 * total / (len(a) + len(b))
    if allow_full:
        # Scattered small differences leave a huge middle; a strided sample
        # badly underestimates similarity.  The full autojunk diff is accurate
        # and bounded (popular tokens are ignored).
        return difflib.SequenceMatcher(None, a, b, autojunk=True).ratio()
    return 2.0 * min(len(a), len(b)) / (len(a) + len(b))


# ---------------- docx side ----------------
def read_docx(path):
    z = zipfile.ZipFile(path)
    body = ET.fromstring(z.read('word/document.xml')).find(W + 'body')

    def ptext(p):
        out = []
        def walk(el):
            for ch in el:
                if ch.tag == W + 'txbxContent':
                    continue          # text boxes are unsupported, see gate below
                if ch.tag == W + 't':
                    out.append(ch.text or '')
                elif ch.tag == W + 'tab':
                    out.append(' ')
                elif ch.tag == W + 'br':
                    out.append('\n')
                elif ch.tag == W + 'noBreakHyphen':
                    out.append('-')
                elif ch.tag == W + 'sym':
                    out.append(sym_text(ch))
                else:
                    walk(ch)
        walk(p)
        return ''.join(out)

    tables = []
    body_chunks = []
    ole = []
    for el in body:
        if el.tag == W + 'tbl':
            rows = []
            for tr in el.findall(W + 'tr'):
                cells = []
                for tc in tr.findall(W + 'tc'):
                    pr = tc.find(W + 'tcPr')
                    gs = pr.find(W + 'gridSpan') if pr is not None else None
                    cells.append((' '.join(
                        strip_list_markers(ptext(p)) for p in tc.findall(W + 'p')),
                                  int(gs.get(W + 'val')) if gs is not None else 1))
                rows.append(cells)
            tables.append(rows)
        elif el.tag == W + 'p':
            t = strip_list_markers(ptext(el))
            # mirror the converter: "5.2BOperating bands" -> "5.2B Operating bands"
            t = re.sub(r'^([0-9][0-9._A-Z]*?)(?=[A-Z][a-z])', r'\1 ', t)
            body_chunks.append(t)
    for o in body.iter(W + 'object'):
        pro = o.find('.//' + O + 'OLEObject')
        if pro is None or 'Equation' not in (pro.get('ProgID') or ''):
            continue                      # e.g. Word.Picture.8 is a figure, not a formula
        im = o.find('.//' + V + 'imagedata')
        if im is not None:
            ole.append(im.get(R + 'id'))
    tb_count = len(list(body.iter(W + 'txbxContent')))
    return tables, ' '.join(body_chunks), z, ole, tb_count


# ---------------- md side ----------------
def read_md(path, md_dir):
    s = open(path, encoding='utf-8').read()
    table_blocks = re.findall(r'<table>.*?</table>', s, flags=re.S)
    tables = []
    for t in table_blocks:
        rows = []
        for r in re.findall(r'<tr>.*?</tr>', t, flags=re.S):
            cells = []
            for m in re.finditer(r'<t[dh]([^>]*)>(.*?)</t[dh]>', r, flags=re.S):
                at = m.group(1)
                cs = re.search(r'colspan=["\']?(\d+)', at)
                rs = re.search(r'rowspan=["\']?(\d+)', at)
                # image/OLE -> PNG links are a whitelisted representation change;
                # drop them before text comparison (same as body text).  Formulas
                # are opaque on the source side too (w:object / m:oMath carry no
                # w:t), so drop $...$ here exactly as read_md does for body text.
                ctext = re.sub(r'!\[[^\]]*\]\([^)]*\)', '', m.group(2))
                ctext = re.sub(r'\$\$.*?\$\$', ' ', ctext, flags=re.S)
                ctext = re.sub(r'\$[^$]*\$', ' ', ctext)
                cells.append((ctext, int(cs.group(1)) if cs else 1,
                              int(rs.group(1)) if rs else 1))
            rows.append(cells)
        tables.append(rows)

    body = re.sub(r'<table>.*?</table>', ' ', s, flags=re.S)
    imgs = re.findall(r'!\[[^\]]*\]\(([^)]+)\)', body)
    body = re.sub(r'!\[[^\]]*\]\([^)]*\)', ' ', body)
    body = re.sub(r'\$\$.*?\$\$', ' ', body, flags=re.S)   # display formulas
    body = re.sub(r'\$[^$]*\$', ' ', body)
    body = re.sub(r'</?su[bp]>', '', body)                 # keep "f<sub>1</sub>" -> "f1"
    # Materialised Word numbering ("- ", "1. ", "1) ") is not in the source
    # w:t text; strip it at line starts and after <br/> before tags vanish.
    body = re.sub(r'(?i)(^|<br\s*/?>)\s*(?:[-*•]\s+(?=\S)|\d+[.)]\s+(?=\S)|[A-Za-z]{1,4}\.\s+(?=\S))',
                  r'\1', body, flags=re.M)
    body = re.sub(r'<[^>]+>', ' ', body)
    body = html.unescape(body)
    body = re.sub(r'^\s*#{1,6}\s*', '', body, flags=re.M)
    body = re.sub(r'^\s*(?:\d+\.|[-*])\s+', '', body, flags=re.M)
    body = re.sub(r'[*`]', '', body)
    return tables, body, imgs


def grid_area_src(rows):
    return sum(c[1] for r in rows for c in r)


def grid_area_md(rows):
    return sum(c[1] * c[2] for r in rows for c in r)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('md')
    ap.add_argument('--eq-map')
    ap.add_argument('--json')
    ap.add_argument('--text-threshold', type=float, default=0.999)
    a = ap.parse_args()

    src_tables, src_body, z, ole, tb_count = read_docx(a.docx)
    md_tables, md_body, md_imgs = read_md(a.md, os.path.dirname(os.path.abspath(a.md)))

    eqmap = {}
    if a.eq_map:
        import csv
        with open(a.eq_map, encoding='utf-8-sig', newline='') as f:
            for row in csv.reader(f):
                if len(row) >= 2 and row[0].strip() and not row[0].startswith('#'):
                    eqmap[row[0].strip().lower()] = row[1]
    mapped = 0
    empty_count = 0
    empty = set()
    if a.eq_map:
        ep = os.path.join(os.path.dirname(os.path.abspath(a.eq_map)),
                          'empty_equations.csv')
        if os.path.exists(ep):
            import csv as _csv
            with open(ep, encoding='utf-8-sig', newline='') as f:
                for row in _csv.DictReader(f):
                    m = (row.get('md5') or '').strip().lower()
                    if m:
                        empty.add(m)
    if eqmap:
        rels = {}
        for r in ET.fromstring(z.read('word/_rels/document.xml.rels')):
            rels[r.get('Id')] = r.get('Target') or ''
        import hashlib
        for rid in ole:
            tgt = rels.get(rid)
            if not tgt:
                continue
            try:
                data = z.read('word/' + tgt.lstrip('/'))
            except KeyError:
                continue
            h = hashlib.md5(data).hexdigest()
            if h in eqmap:
                mapped += 1
            elif h in empty:
                empty_count += 1

    gates = {}
    failures = []

    # --- tables: count / rows / area
    src_rows = sum(len(t) for t in src_tables)
    md_rows = sum(len(t) for t in md_tables)
    src_area = sum(grid_area_src(t) for t in src_tables)
    md_area = sum(grid_area_md(t) for t in md_tables)
    ok = (len(src_tables) == len(md_tables) and src_rows == md_rows and src_area == md_area)
    gates['tables'] = {'pass': ok, 'src': len(src_tables), 'out': len(md_tables),
                       'rows_src': src_rows, 'rows_out': md_rows,
                       'area_src': src_area, 'area_out': md_area}
    if not ok:
        failures.append({'kind': 'table_structure',
                         'detail': 'count/rows/area mismatch'})
    else:
        for i, (st, mt) in enumerate(zip(src_tables, md_tables)):
            if len(st) != len(mt) or grid_area_src(st) != grid_area_md(mt):
                failures.append({'kind': 'table_shape', 'table': i + 1,
                                 'rows': [len(st), len(mt)],
                                 'area': [grid_area_src(st), grid_area_md(mt)]})

    # --- cell text (normalized, concatenated in document order)
    src_cells = ''.join(norm_text(c[0], strip_tags=False) for t in src_tables for r in t for c in r)
    md_cells = ''.join(norm_text(c[0]) for t in md_tables for r in t for c in r)
    cell_equal = src_cells == md_cells
    cell_ratio = 1.0 if cell_equal else seq_ratio(src_cells, md_cells, allow_full=False)
    gates['cells'] = {'pass': cell_equal,
                      'ratio': round(cell_ratio, 6),
                      'len_src': len(src_cells), 'len_out': len(md_cells)}
    if not gates['cells']['pass']:
        failures.append({'kind': 'cell_text', 'ratio': round(cell_ratio, 6)})

    # --- body text (content-only: drop whitespace and punctuation, which the
    # converter legitimately adds/removes across runs, <br/> and formulas;
    # compare the alphanumeric/Greek character stream)
    ta = re.sub(r'[^0-9A-Za-zͰ-Ͽ]', '', map_pua(src_body))
    tb = re.sub(r'[^0-9A-Za-zͰ-Ͽ]', '', map_pua(md_body))
    body_ratio = seq_ratio(ta, tb) if ta else 1.0
    gates['text'] = {'pass': body_ratio >= a.text_threshold,
                     'ratio': round(body_ratio, 6), 'tokens_src': len(ta), 'tokens_out': len(tb)}
    if not gates['text']['pass']:
        failures.append({'kind': 'body_text', 'ratio': round(body_ratio, 6)})

    # --- images
    base = os.path.dirname(os.path.abspath(a.md))
    missing = [p for p in md_imgs if not os.path.exists(os.path.join(base, p.replace('/', os.sep)))]
    gates['images'] = {'pass': not missing, 'refs': len(md_imgs), 'unresolved': len(missing)}
    if missing:
        failures.append({'kind': 'image_missing', 'files': missing[:10]})

    # --- equations
    if eqmap:
        covered = mapped + empty_count
        gates['equations'] = {'pass': covered == len(ole), 'ole': len(ole),
                              'mapped': mapped, 'empty': empty_count,
                              'unmapped': len(ole) - covered}
        if covered != len(ole):
            failures.append({'kind': 'equation_unmapped', 'unmapped': len(ole) - covered})

    result = {'docx': a.docx, 'md': a.md, 'gates': gates, 'failures': failures,
              'unsupported': {'textboxes': tb_count}}
    ok_all = all(g['pass'] for g in gates.values())
    result['pass'] = ok_all

    text = json.dumps(result, ensure_ascii=False, indent=2)
    if a.json:
        with open(a.json, 'w', encoding='utf-8') as f:
            f.write(text)
    print(text)
    return 0 if ok_all else 1


if __name__ == '__main__':
    sys.exit(main())
