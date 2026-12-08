#!/usr/bin/env python3
"""Batch mode: prepare an entire corpus for conversion + visual review.

Unlike the per-document pipeline, the unit here is a ROOT directory.  It:

  1. converts every .doc -> .docx (WPS COM) if needed;
  2. runs docx2md / validate / lint / mtef_propose for every document;
  3. builds a CORPUS-WIDE review queue, deduped by MTEF stream hash and image
     md5 (the same formula across specs is reviewed once);
  4. renders source images and LaTeX proposals, composes review sheets;
  5. writes assignments for review agents.

It never calls an LLM.  Run batch_finalize.py afterwards to merge verdicts,
re-convert everything and write per-document acceptance.

Usage:
  python -I batch_prepare.py <root> [--workers 4] [--eq-map equations.csv]
         [--skip-doc2docx] [--review-mapped] [--no-omml]
         [--only SUBSTR] [--max-items N] [--no-convert]
"""
import os, sys, re, io, csv, json, time, hashlib, zipfile, argparse, subprocess
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')
except AttributeError:
    pass

TOOLS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, TOOLS)
from mtef_compare import iter_objects, parse_ole
from mtef2latex import parse_mtef, render_sequence
import render_src

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
O = '{urn:schemas-microsoft-com:office:office}'

PY = sys.executable


def log(msg):
    print('[%s] %s' % (time.strftime('%H:%M:%S'), msg), flush=True)


def run(cmd, timeout=7200):
    r = subprocess.run(cmd, capture_output=True, text=True,
                       encoding='utf-8', errors='replace', timeout=timeout)
    return r.returncode, (r.stdout or '') + (r.stderr or '')


def load_eqmap(path):
    s = {}
    with open(path, encoding='utf-8-sig', newline='') as f:
        for r in csv.reader(f):
            if len(r) >= 2 and r[0].strip() and not r[0].startswith('#'):
                s[r[0].strip().lower()] = r[1].strip()
    return s


def discover(root, only=None):
    specs = []
    for spec in sorted(os.listdir(root)):
        d = os.path.join(root, spec)
        if not os.path.isdir(d) or spec in ('corpus',):
            continue
        docs = []
        for f in sorted(os.listdir(d)):
            if f.startswith('~$') or not f.lower().endswith(('.docx', '.doc')):
                continue
            if only and only not in f and only not in spec:
                continue
            docs.append(os.path.join(d, f))
        if docs:
            specs.append({'spec': spec, 'dir': d, 'files': docs})
    return specs


def convert_docs(specs, skip):
    for sp in specs:
        for p in list(sp['files']):
            if p.lower().endswith('.doc'):
                out = os.path.splitext(p)[0] + '.docx'
                if skip:
                    sp['files'].remove(p)
                    if os.path.exists(out):
                        sp['files'].append(out)
                    continue
                if not (os.path.exists(out) and os.path.getsize(out) > 0):
                    rc, msg = run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass',
                                   '-File', os.path.join(TOOLS, 'doc2docx.ps1'),
                                   '-Path', p, '-OutPath', out], timeout=1800)
                    if rc != 0 or not os.path.exists(out):
                        log('DOC2DOCX FAIL %s %s' % (p, msg[-300:]))
                        continue
                sp['files'].remove(p)
                sp['files'].append(out)
    # .doc + .docx may coexist: replacing the .doc entry appends a path that is
    # already in the list, which would queue the same document twice and make
    # two worker threads write the same *_work directory concurrently.
    for sp in specs:
        seen, uniq = set(), []
        for p in sp['files']:
            q = os.path.normcase(os.path.abspath(p))
            if q not in seen:
                seen.add(q)
                uniq.append(p)
        sp['files'] = sorted(uniq)
    return specs


def scan_docx(path):
    z = zipfile.ZipFile(path)
    xml = z.read('word/document.xml').decode('utf-8', 'ignore')
    omml = len(re.findall(r'<m:oMath[ >]', xml))
    tbl = len(re.findall(r'<w:tbl[ >]', xml))
    chars = len(re.sub(r'<[^>]+>', '', xml))
    return {'tables': tbl, 'omml': omml, 'chars': chars}


def process_one_doc(spec, specdir, p, eqmap_path, conflicts, no_convert=False):
    stem = os.path.splitext(os.path.basename(p))[0]
    work = os.path.join(specdir, stem + '_work')
    md = os.path.join(specdir, stem + '_docx2md.md')
    rec = {'spec': spec, 'stem': stem, 'docx': p, 'work': work,
           'md': md, 'is_cover': 'cover' in stem.lower()}
    try:
        rec['scan'] = scan_docx(p)
        if no_convert:
            rec['convert_rc'] = 0
            rec['ok'] = True
            return rec
        rc, msg = run([PY, '-I', os.path.join(TOOLS, 'docx2md.py'), p, md,
                       '--eq-map', eqmap_path])
        rec['convert_rc'] = rc
        if rc != 0:
            raise RuntimeError('docx2md rc=%s %s' % (rc, msg[-300:]))
        os.makedirs(work, exist_ok=True)
        run([PY, '-I', os.path.join(TOOLS, 'validate.py'), p, md,
             '--eq-map', eqmap_path, '--json', os.path.join(work, 'validation.json')])
        run([PY, '-I', os.path.join(TOOLS, 'lint_md.py'), md,
             '--json', os.path.join(work, 'lint.json')])
        run([PY, '-I', os.path.join(TOOLS, 'mtef_propose.py'), p,
             '--eq-map', eqmap_path, '--outdir', os.path.join(work, 'eq_work'),
             '--conflicts', conflicts])
        rec['ok'] = True
    except Exception as e:
        rec['ok'] = False
        rec['error'] = '%s: %s' % (type(e).__name__, e)
        log('FAIL %s: %s' % (stem, e))
    return rec


def mtef_latex(work):
    """md5 -> (status, latex) from mtef_proposals_meta.csv."""
    p = os.path.join(work, 'eq_work', 'mtef_proposals_meta.csv')
    d = {}
    if os.path.exists(p):
        with open(p, encoding='utf-8-sig', newline='') as f:
            for r in csv.DictReader(f):
                d[r['md5'].strip().lower()] = (r['status'], r.get('latex') or '')
    return d


def build_queue(docs, eqmap, review_mapped=False, max_items=None):
    queue = []
    seen_mtef = {}
    seen_img = set()
    counts = {'mtef': 0, 'image': 0, 'figure': 0, 'mtef_error': 0}
    for rec in docs:
        if not rec.get('ok') or rec['is_cover']:
            continue
        order = 0
        # --- equation OLE, deduped by MTEF stream hash
        meta = mtef_latex(rec['work'])
        ole_md5 = set()
        for ole_data, md5, ctx_el in iter_objects(rec['docx']):
            md5 = md5.lower()
            ole_md5.add(md5)
            if md5 in eqmap and not review_mapped:
                continue
            try:
                stream = parse_ole(ole_data)
                h = hashlib.sha1(stream).hexdigest()
            except Exception:
                stream, h = None, 'md5:' + md5
            if h in seen_mtef:
                continue
            status, latex = meta.get(md5, (None, ''))
            if status is None or not latex:
                # mapped formula with --review-mapped, or no proposal: parse here
                try:
                    recs, ver = parse_mtef(stream)
                    latex = render_sequence(recs)
                    status = 'ok'
                except Exception as e:
                    status = 'error: %s' % type(e).__name__
                    latex = ''
            ctx = ''.join(t.text or '' for t in ctx_el.iter(W + 't'))[:160]
            if status != 'ok' or not latex:
                # parser cannot produce LaTeX -> treat as a pure-image transcription
                counts['mtef_error'] += 1
                item = {'id': 'IMG-' + md5[:12], 'kind': 'image', 'md5': md5,
                        'mtef_hash': h, 'latex': '', 'context': ctx,
                        'docx': rec['docx'], 'stem': rec['stem'], 'state': status}
                seen_img.add(md5)
                queue.append(item)
                counts['image'] += 1
            else:
                item = {'id': 'MTEF-' + h[:10], 'kind': 'mtef', 'md5': md5,
                        'mtef_hash': h, 'latex': latex, 'context': ctx,
                        'docx': rec['docx'], 'stem': rec['stem'], 'state': 'ok'}
                seen_mtef[h] = item
                queue.append(item)
                counts['mtef'] += 1
            if max_items and counts['mtef'] + counts['image'] + counts['figure'] >= max_items:
                return queue, counts
        # --- images (pict / drawing / non-equation OLE)
        for im in render_src.iter_images(rec['docx']):
            md5 = im['md5'].lower()
            if md5 in eqmap and not review_mapped:
                continue
            if md5 in ole_md5:
                continue
            if md5 in seen_img:
                continue
            kind = im['kind']
            prog = (im.get('progid') or '')
            cx, cy = im.get('size') or (0, 0)
            is_fig = (kind == 'ole' and ('Visio' in prog or 'Picture' in prog or 'Word.Document' in prog)) \
                     or (kind == 'drawing' and (cx > 900000 or cy > 900000))
            seen_img.add(md5)
            item = {'id': ('FIG-' if is_fig else 'IMG-') + md5[:12],
                    'kind': 'figure' if is_fig else 'image', 'md5': md5,
                    'latex': '', 'context': (im.get('context') or '')[:160],
                    'docx': rec['docx'], 'stem': rec['stem']}
            queue.append(item)
            counts[item['kind']] += 1
            if max_items and counts['mtef'] + counts['image'] + counts['figure'] >= max_items:
                return queue, counts
    return queue, counts


def write_queue(corpus, queue):
    p = os.path.join(corpus, 'review_queue.csv')
    with open(p, 'w', encoding='utf-8', newline='') as f:
        w = csv.DictWriter(f, fieldnames=['id', 'kind', 'md5', 'mtef_hash', 'latex',
                                          'context', 'docx', 'stem', 'state', 'image'])
        w.writeheader()
        for it in queue:
            row = {k: it.get(k, '') for k in w.fieldnames}
            row['image'] = it.get('image', '')
            w.writerow(row)
    return p


def render_sources(corpus, queue, workers):
    src_dir = os.path.join(corpus, 'src_render')
    os.makedirs(src_dir, exist_ok=True)
    by_doc = {}
    for it in queue:
        if not it.get('docx') or not it.get('md5'):
            continue
        by_doc.setdefault(it['docx'], set()).add(it['md5'])
    only_dir = os.path.join(corpus, '_only')
    os.makedirs(only_dir, exist_ok=True)
    for docx, md5s in by_doc.items():
        only = os.path.join(only_dir, hashlib.md5(docx.encode()).hexdigest() + '.csv')
        with open(only, 'w', encoding='utf-8', newline='') as f:
            w = csv.writer(f)
            for m in md5s:
                w.writerow([m])
        rc, msg = run([PY, '-I', os.path.join(TOOLS, 'render_src.py'),
                       docx, src_dir, str(workers), '--only', only])
        if rc != 0:
            log('render_src FAIL %s %s' % (docx, msg[-200:]))


def render_tex(corpus, queue):
    items = [{'md5': it['md5'], 'tex': it['latex']}
             for it in queue if it['kind'] == 'mtef' and it.get('latex')]
    if not items:
        return
    p = os.path.join(corpus, 'tex_items.json')
    json.dump(items, open(p, 'w', encoding='utf-8'), ensure_ascii=False)
    rc, msg = run(['node', os.path.join(TOOLS, 'eqrender', 'render_batch.js'),
                   p, os.path.join(corpus, 'tex_render')])
    log('tex render rc=%s %s' % (rc, msg.strip().splitlines()[-1] if msg.strip() else ''))


def prepare_omml(corpus, docs, workers):
    """Per-document OMML pairs; returns assignment items."""
    items = []
    for rec in docs:
        if not rec.get('ok') or rec['is_cover'] or not rec['scan'].get('omml'):
            continue
        w = rec['work']
        pdf = os.path.join(w, 'source.pdf')
        op = os.path.join(w, 'eq_work', 'omml_pairs')
        man = os.path.join(op, 'manifest.csv')
        # idempotent resume: a completed manifest means pairs+render+compose
        # are already on disk; re-running them costs minutes per document.
        if not os.path.exists(man):
            if not os.path.exists(pdf):
                lock = pdf + '.lock'
                while os.path.exists(lock):
                    time.sleep(10)
            if not os.path.exists(pdf):
                run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass',
                     '-File', os.path.join(TOOLS, 'doc2pdf.ps1'),
                     '-Path', rec['docx'], '-OutPath', pdf], timeout=1800)
            if not os.path.exists(pdf):
                log('OMML: no PDF for %s' % rec['stem'])
                continue
            run([PY, '-I', os.path.join(TOOLS, 'omml_pairs.py'), w, rec['docx'], pdf])
            items_json = os.path.join(op, 'items.json')
            if os.path.exists(items_json):
                run(['node', os.path.join(TOOLS, 'eqrender', 'render_batch.js'),
                     items_json, os.path.join(op, 'render')])
            run([PY, '-I', os.path.join(TOOLS, 'compose_omml.py'), w])
        if os.path.exists(man):
            with open(man, encoding='utf-8-sig', newline='') as f:
                for r in csv.DictReader(f):
                    items.append({'kind': 'omml', 'id': rec['stem'] + '-' + r['id'],
                                  'image': r['image'], 'csv': '', 'latex': r['latex'],
                                  'context': r.get('context', '')})
    return items


def write_assignments(corpus, sheets, omml_items, per_sheet=8):
    adir = os.path.join(corpus, 'assignments')
    os.makedirs(adir, exist_ok=True)
    groups = {}
    for s in sheets:
        kind = 'mtef' if s['kind'] == 'hard' else s['kind']
        groups.setdefault(kind, []).append(
            {'kind': kind, 'id': s['id'], 'image': s['image'], 'csv': s.get('csv', '')})
    if omml_items:
        groups.setdefault('omml', []).extend(omml_items)
    n = 0
    for kind, items in groups.items():
        step = per_sheet
        for i in range(0, len(items), step):
            batch = items[i:i + step]
            out = os.path.join(adir, 'assign_%03d.json' % n)
            with open(out, 'w', encoding='utf-8') as f:
                json.dump({'assignment': 'A%03d' % n, 'kind': kind,
                           'items': batch}, f, ensure_ascii=False, indent=1)
            n += 1
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('root')
    ap.add_argument('--workers', type=int, default=4)
    ap.add_argument('--eq-map', default=os.path.join(TOOLS, 'equations.csv'))
    ap.add_argument('--conflicts', default=os.path.join(TOOLS, 'mtef_conflicts.csv'))
    ap.add_argument('--skip-doc2docx', action='store_true')
    ap.add_argument('--review-mapped', action='store_true')
    ap.add_argument('--no-omml', action='store_true')
    ap.add_argument('--only')
    ap.add_argument('--max-items', type=int, default=0)
    ap.add_argument('--no-convert', action='store_true',
                    help='skip docx2md/validate/lint/mtef_propose (reuse existing)')
    args = ap.parse_args()
    root = os.path.abspath(args.root)
    corpus = os.path.join(root, 'corpus')
    os.makedirs(corpus, exist_ok=True)
    t0 = time.time()
    eqmap = load_eqmap(args.eq_map)
    log('root=%s docs-scan...' % root)
    specs = discover(root, args.only)
    if not args.skip_doc2docx:
        specs = convert_docs(specs, False)
    jobs = []
    for sp in specs:
        for p in sorted(sp['files']):
            if p.lower().endswith('.docx'):
                jobs.append((sp['spec'], sp['dir'], p))
    log('docs to process: %d' % len(jobs))
    docs = []
    with ThreadPoolExecutor(max_workers=max(1, args.workers)) as ex:
        futs = [ex.submit(process_one_doc, sp, sd, p, args.eq_map,
                          args.conflicts, args.no_convert)
                for sp, sd, p in jobs]
        for fu in as_completed(futs):
            docs.append(fu.result())
    docs.sort(key=lambda r: (r['spec'], r['stem']))
    log('docs=%d ok=%d' % (len(docs), sum(1 for d in docs if d.get('ok'))))
    queue, counts = build_queue(docs, eqmap, args.review_mapped, args.max_items or None)
    omml_items = [] if args.no_omml else prepare_omml(corpus, docs, args.workers)
    for it in omml_items:
        queue.append({'id': it['id'], 'kind': 'omml', 'md5': '', 'mtef_hash': '',
                      'latex': it.get('latex', ''), 'context': it.get('context', ''),
                      'docx': '', 'stem': '', 'state': 'ok',
                      'image': it.get('image', '')})
    counts['omml'] = len(omml_items)
    write_queue(corpus, queue)
    log('queue %s' % json.dumps(counts))
    render_sources(corpus, queue, args.workers)
    render_tex(corpus, queue)
    rc, msg = run([PY, '-I', os.path.join(TOOLS, 'compose_sheets.py'), corpus])
    log('compose rc=%s %s' % (rc, msg.strip().splitlines()[-1] if msg.strip() else ''))
    log('omml items=%d' % len(omml_items))
    sheets = []
    man = os.path.join(corpus, 'sheets', 'manifest.csv')
    if os.path.exists(man):
        with open(man, encoding='utf-8-sig', newline='') as f:
            sheets = list(csv.DictReader(f))
    n = write_assignments(corpus, sheets, omml_items)
    report = {'root': root, 'docs': docs, 'queue': counts,
              'sheets': sheets, 'assignments': n,
              'omml_items': len(omml_items), 'seconds': round(time.time() - t0, 1)}
    json.dump(report, open(os.path.join(corpus, 'corpus_report.json'), 'w',
                           encoding='utf-8'), ensure_ascii=False, indent=1)
    log('assignments=%d report=%s' % (n, os.path.join(corpus, 'corpus_report.json')))
    log('DONE %.0fs' % (time.time() - t0))


if __name__ == '__main__':
    main()
