#!/usr/bin/env python3
"""Build source-PDF vs LaTeX verification pairs for OMML (m:oMath) formulas.

This is 工序 4.5's OMML companion to visual_pairs.py: OMML formulas are not
images, so they cannot be compared by visual_pairs.py.  We locate each OMML
formula's paragraph in a rendered PDF and crop a full-width band around it.

IMPORTANT: export the PDF with Microsoft Word, not WPS.  WPS COM's PDF export
drops some inline OMML formulas (they render as blank gaps), which makes the
visual check meaningless.  `doc2pdf.ps1` tries Word first for this reason.

Localization:
  1. track the nearest preceding heading (clause) for every OMML formula;
  2. find that heading's page in the PDF (whitespace-insensitive match);
  3. search that section (page .. page+3) for the longest contiguous run of
     tokens from the formula's paragraph; crop the full page width around it;
  4. if no text match, crop the whole section page;
  5. fill any still-unknown page from document order (formulas are in order).

Usage:
  python -I omml_pairs.py <work> <docx> <source.pdf>
Writes (under <work>/eq_work/omml_pairs/):
  locate.json      id,page,crop,latex,context,anchor,heading  (for compose)
  items.json       [{md5:id, tex:latex-without-$}]            (for render_batch)
  manifest_raw.json
"""
import sys, os, re, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import xml.etree.ElementTree as ET
import pymupdf as fitz
import docx2md as D

W = sys.argv[1]
DOCX = sys.argv[2]
PDF = sys.argv[3]
EQ = os.path.join(W, 'eq_work')
OUT = os.path.join(EQ, 'omml_pairs')
os.makedirs(OUT, exist_ok=True)
WN, M = D.W, D.M

conv = D.Conv(DOCX, os.path.join(W, '_omml_pairs_tmp.md'))
root = ET.fromstring(conv.z.read('word/document.xml'))

# style id -> name (follow basedOn chains)
styles, based = {}, {}
sxml = conv.z.read('word/styles.xml').decode('utf-8', 'ignore')
for m in re.finditer(r'<w:style [^>]*w:styleId="([^"]+)"[^>]*>(.*?)</w:style>', sxml, re.S):
    nm = re.search(r'<w:name w:val="([^"]+)"', m.group(2))
    if nm:
        styles[m.group(1)] = nm.group(1)
    b = re.search(r'<w:basedOn w:val="([^"]+)"', m.group(2))
    if b:
        based[m.group(1)] = b.group(1)

def style_name(pid):
    seen = set()
    while pid and pid not in seen:
        seen.add(pid)
        if pid in styles:
            return styles[pid]
        pid = based.get(pid)
    return ''

def is_heading(p):
    ppr = p.find(WN + 'pPr')
    if ppr is None:
        return False
    ps = ppr.find(WN + 'pStyle')
    if ps is None:
        return False
    return 'heading' in style_name(ps.get(WN + 'val')).lower()

def ptext(p):
    return ''.join(t.text or '' for t in p.iter(WN + 't'))

def toks(s):
    s = s.replace(' ', ' ').replace('‑', '-').replace('–', '-')
    # docx headings carry no space between the clause number and the title
    s = re.sub(r'^([0-9A-Z]+(?:\.[0-9A-Z]+)+)(?=[A-Za-z])', r'\1 ', s)
    out = []
    for x in s.split():
        x = re.sub(r'^[^0-9A-Za-z]+|[^0-9A-Za-z]+$', '', x).lower()
        if x:
            out.append(x)
    return out

# document order: headings + paragraphs that contain OMML
items = []
heading = ''
prev_para = ''
idx = 0

def walk(el, in_table=False, table_ctx=''):
    global heading, idx, prev_para
    for ch in el:
        if ch.tag == WN + 'p':
            txt = ptext(ch).strip()
            if (not in_table) and is_heading(ch):
                heading = txt
            for m in ch.iter(M + 'oMath'):
                idx += 1
                # display equations often have no text of their own: fall back
                # to the preceding paragraph so they can still be located
                ctx_txt = txt if txt.strip() else (table_ctx if in_table else prev_para)
                items.append({'id': 'O%03d' % idx, 'heading': heading,
                              'context': ctx_txt,
                              'table_context': table_ctx if in_table else '',
                              'latex': conv.omml(m)})
            if not in_table and txt:
                prev_para = txt
        elif ch.tag == WN + 'tbl':
            walk(ch, True, prev_para)
        elif ch.tag in (WN + 'tr', WN + 'tc'):
            walk(ch, True, table_ctx)
        elif ch.tag == WN + 'sdt':
            c = ch.find(WN + 'sdtContent')
            if c is not None:
                walk(c, in_table, table_ctx)

walk(root.find(WN + 'body'))

pdf = fitz.open(PDF)
page_lines, page_flat = [], []
tok_pages = {}          # token -> set(page index); keeps per-item search cheap
for pi, pg in enumerate(pdf):
    lines = {}
    for w in pg.get_text('words'):
        t = re.sub(r'^[^0-9A-Za-z]+|[^0-9A-Za-z]+$', '', w[4]).lower()
        if t:
            lines.setdefault((w[5], w[6]), []).append((t, w[0], w[1], w[2], w[3]))
            tok_pages.setdefault(t, set()).add(pi)
    page_lines.append(list(lines.values()))
    page_flat.append(re.sub(r'\s+', '', pg.get_text('text').lower()))

_hpage_cache = {}

def heading_pages(h):
    if h in _hpage_cache:
        return _hpage_cache[h]
    ht = toks(h)
    if not ht:
        _hpage_cache[h] = []
        return []
    hflat = re.sub(r'\s+', '', h.lower())
    pages = [pi for pi, flat in enumerate(page_flat) if hflat and hflat in flat]
    if not pages:
        pages = [pi for pi, txt in enumerate(page_flat) if ht[0] in txt]
    _hpage_cache[h] = pages
    return pages

def run_pages(run):
    """Pages containing every token of the run.  A contiguous run can only
    match on such a page, so this is an exact (not heuristic) filter."""
    inter = None
    for t in run:
        pages = tok_pages.get(t)
        if not pages:
            return set()
        inter = set(pages) if inter is None else inter & pages
        if not inter:
            return set()
    return inter

def _prefix_runs(tokens, maxlen=10):
    """Runs anchored at the start of the context, longest first.  Mid-sentence
    fragments produce false pages (common 3GPP phrases recur on many pages)."""
    n = len(tokens)
    runs = [tokens[:k] for k in range(min(n, maxlen), 2, -1)]
    if n >= 4:
        for k in range(min(n, 6), 3, -1):
            for s in range(1, n - k + 1):
                runs.append(tokens[s:s + k])
    return runs

def _has_digit(run):
    return any(re.search(r'[0-9]', t) for t in run)

def _find_run(run, pi, line_start=False):
    size = len(run)
    for ws in page_lines[pi]:
        seq = [x[0] for x in ws]
        for j in range(len(seq) - size + 1):
            if seq[j:j + size] == run:
                if line_start and j > 1:
                    continue
                return ws[j:j + size]
    return None

def page_matches(tokens, single=True):
    """page -> (prefix run len, substring run len, matched words).

    Captions are located by their *prefix* run; mid-sentence fragments are
    only a fallback, otherwise a long common phrase elsewhere can beat the
    real caption.

    Runs are tried longest-first and only on pages that contain every token of
    the run (run_pages), which is an exact pre-filter: a contiguous run cannot
    match anywhere else.  First hit per page wins, so every page keeps the
    same (longest) match the exhaustive scan would have found."""
    if not tokens:
        return {}
    n = len(tokens)
    pre_runs = [tokens[:k] for k in range(min(n, 10), 2, -1)]
    sub_runs = [tokens[st:st + k] for k in range(min(n, 10), 3, -1)
                for st in range(1, n - k + 1)]
    ls = tokens[0] in ('table', 'figure')
    best = {}

    def scan(runs, prefix):
        for run in runs:
            if len(run) < 3 and not _has_digit(run):
                continue
            for pi in run_pages(run):
                if pi in best:
                    continue
                found = _find_run(run, pi, ls)
                if found:
                    best[pi] = (len(run), 0, found) if prefix else (0, len(run), found)

    scan(pre_runs, True)
    scan(sub_runs, False)
    if single and not best:
        # lowest-priority anchor: a numeric token anywhere on the page.
        for t in tokens:
            if not re.search(r'[0-9]', t):
                continue
            for pi in tok_pages.get(t, ()):
                if pi in best:
                    continue
                for ws in page_lines[pi]:
                    hit = [w for w in ws if w[0] == t]
                    if hit:
                        best[pi] = (0, 1, [hit[0]])
                        break
    return best

def refine_on_page(tokens, pi):
    """Tighten the anchor on a known page: prefix run, then a numeric token."""
    if pi is None or pi < 0 or pi >= len(page_lines):
        return None
    ls = bool(tokens) and tokens[0] in ('table', 'figure')
    for run in _prefix_runs(tokens):
        if len(run) < 2:
            continue
        found = _find_run(run, pi, ls)
        if found:
            return found
    for t in tokens:
        if not re.search(r'[0-9]', t):
            continue
        for ws in page_lines[pi]:
            for w in ws:
                if w[0] == t:
                    return [w]
    return None

def choose_page(cand, last_page, prefer_last=False):
    """Prefer the longest prefix match; only fall back to substring matches.
    Ties: captions prefer the last occurrence, sentences the first."""
    if not cand:
        return None
    def pick(items):
        if last_page is not None:
            later = [x for x in items if x[0] >= last_page - 2]
            if later:
                items = later
            else:
                return None
        return items
    pref = pick([(pi, p) for pi, (p, _s, _w) in cand.items() if p])
    if pref:
        best = max(x[1] for x in pref)
        pages = [pi for pi, n in pref if n == best]
        return max(pages) if prefer_last else min(pages)
    sub = pick([(pi, s) for pi, (_p, s, _w) in cand.items() if s])
    if sub:
        best = max(x[1] for x in sub)
        pages = [pi for pi, n in sub if n == best]
        return max(pages) if prefer_last else min(pages)
    return None

def heading_near(h, last_page):
    ps = heading_pages(h)
    if not ps:
        return None
    if last_page is None:
        return ps[-1]
    ok = [p for p in ps if p >= last_page - 1]
    return ok[0] if ok else ps[-1]

out = []
last_page = None
for it in items:
    ctx = toks(it['context'])
    tctx = toks(it.get('table_context') or '')
    page = None
    ws = None
    anchor = 'heading'

    # Table cells: anchor by the table caption (unique), then refine by the
    # cell text on that page.  This avoids short cell strings like "161 321"
    # that are split across PDF cells and cannot form a contiguous match.
    if tctx:
        hit = page_matches(tctx)
        pi = choose_page(hit, last_page, prefer_last=True)
        if pi is not None:
            ws = refine_on_page(ctx, pi) or hit[pi][2]
            page = pi
            anchor = 'table'
    if page is None and ctx:
        hit = page_matches(ctx)
        pi = choose_page(hit, last_page, prefer_last=False)
        if pi is not None:
            ws = hit[pi][2]
            page = pi
            anchor = 'text'
    if page is None:
        hp = heading_near(it['heading'], last_page) if it['heading'] else None
        page = hp
        anchor = 'page'
    if page is None:
        out.append({'id': it['id'], 'page': 0, 'crop': None,
                    'latex': it['latex'], 'context': it['context'][:160],
                    'anchor': anchor, 'heading': it['heading']})
        continue

    pg = pdf[page]
    if ws:
        crop = fitz.Rect(30, max(0, min(a[2] for a in ws) - 70),
                         pg.rect.width - 30,
                         min(pg.rect.height, max(a[4] for a in ws) + 520))
    else:
        crop = fitz.Rect(30, 30, pg.rect.width - 30, pg.rect.height - 30)
    out.append({'id': it['id'], 'page': page + 1,
                'crop': [round(x, 1) for x in crop],
                'latex': it['latex'], 'context': it['context'][:160],
                'anchor': anchor, 'heading': it['heading']})
    last_page = page if last_page is None else max(last_page, page)

# fill unknown pages from document order
last = 0
for o in out:
    if o['page']:
        last = o['page']
    elif last:
        o['page'] = last
        o['anchor'] = 'neighbour'
nxt = 0
for o in reversed(out):
    if o['page']:
        nxt = o['page']
    elif nxt:
        o['page'] = nxt
        o['anchor'] = 'neighbour'
for o in out:
    if o['page'] and not o['crop']:
        pg = pdf[o['page'] - 1]
        o['crop'] = [30, 30, round(pg.rect.width - 30, 1), round(pg.rect.height - 30, 1)]

with open(os.path.join(OUT, 'locate.json'), 'w', encoding='utf-8') as f:
    json.dump(out, f, ensure_ascii=False, indent=1)

def bare(tex):
    t = (tex or '').strip()
    if t.startswith('$') and t.endswith('$') and len(t) > 1:
        t = t[1:-1]
    return t

with open(os.path.join(OUT, 'items.json'), 'w', encoding='utf-8') as f:
    json.dump([{'md5': o['id'], 'tex': bare(o['latex'])} for o in out], f,
              ensure_ascii=False)
with open(os.path.join(OUT, 'manifest_raw.json'), 'w', encoding='utf-8') as f:
    json.dump([{k: v for k, v in o.items() if k != 'crop'} for o in out], f,
              ensure_ascii=False, indent=1)

print('omml=%d located=%d -> %s' % (len(out), sum(1 for o in out if o['page']), OUT))
