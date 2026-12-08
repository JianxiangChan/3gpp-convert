#!/usr/bin/env python3
"""Batch mode: merge review verdicts, re-convert the corpus, write acceptance.

Reads <root>/corpus/reviews/*.json produced by review agents:

  [{"id":"MTEF-...","kind":"mtef","verdict":"match|mismatch|uncertain",
    "latex":"...optional correction...","differences":[],"evidence":""}]

Accepted mappings (mtef match, image match with a transcribed latex, or a
correction) are merged into equations.csv with a backup and an audit trail.
Then every document is re-converted with the expanded map, re-validated, and
a per-document acceptance summary plus a corpus overview is written.

Usage:
  python -I batch_finalize.py <root> [--eq-map equations.csv]
         [--corrections corpus/corrections.csv] [--no-reconvert]
"""
import os, sys, csv, json, time, shutil, argparse, subprocess, hashlib
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')
except AttributeError:
    pass

TOOLS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, TOOLS)
from mtef_compare import iter_objects, parse_ole

PY = sys.executable


def log(msg):
    print('[%s] %s' % (time.strftime('%H:%M:%S'), msg), flush=True)


def run(cmd, timeout=7200):
    r = subprocess.run(cmd, capture_output=True, text=True,
                       encoding='utf-8', errors='replace', timeout=timeout)
    return r.returncode, (r.stdout or '') + (r.stderr or '')


def read_csv_map(path):
    rows = []
    with open(path, encoding='utf-8-sig', newline='') as f:
        for r in csv.reader(f):
            if len(r) >= 2 and r[0].strip() and not r[0].startswith('#'):
                rows.append((r[0].strip().lower(), r[1]))
    return rows


def load_reviews(corpus):
    out = {}
    rdir = os.path.join(corpus, 'reviews')
    if not os.path.isdir(rdir):
        return out
    for f in sorted(os.listdir(rdir)):
        if not f.lower().endswith('.json'):
            continue
        try:
            data = json.load(open(os.path.join(rdir, f), encoding='utf-8'))
        except Exception as e:
            log('WARN bad review %s: %s' % (f, e))
            continue
        if isinstance(data, dict):
            data = data.get('verdicts', [])
        for x in data:
            if x.get('id'):
                out[x['id']] = x
    return out


def load_corrections(corpus):
    p = os.path.join(corpus, 'corrections.csv')
    d = {}
    if os.path.exists(p):
        with open(p, encoding='utf-8-sig', newline='') as f:
            for r in csv.DictReader(f):
                key = (r.get('md5') or r.get('id') or '').strip().lower()
                if key:
                    d[key] = r.get('latex', '')
    return d


def md5_hash_map(docs):
    """display-image md5 -> MTEF stream hash, across the whole corpus."""
    out = {}
    for _spec, _d, p in docs:
        try:
            for ole_data, md5, _ctx in iter_objects(p):
                try:
                    out[md5.lower()] = hashlib.sha1(parse_ole(ole_data)).hexdigest()
                except Exception:
                    continue
        except Exception:
            continue
    return out


def merge_into_eqmap(eq_path, delta, audit_path, source):
    existing = read_csv_map(eq_path)
    seen = {k: v for k, v in existing}
    added, skipped, conflicts = [], 0, []
    for k, v in delta:
        if k in seen:
            if seen[k] == v:
                skipped += 1
            else:
                conflicts.append((k, seen[k], v))
        else:
            seen[k] = v
            added.append((k, v))
    backup = eq_path + '.bak_before_batch_' + time.strftime('%Y%m%d_%H%M%S')
    shutil.copyfile(eq_path, backup)
    with open(eq_path, 'w', encoding='utf-8', newline='') as f:
        w = csv.writer(f)
        w.writerow(['# md5', 'latex'])
        for k, v in existing:
            w.writerow([k, v])
        for k, v in added:
            w.writerow([k, v])
    if added:
        exists = os.path.exists(audit_path)
        with open(audit_path, 'a', encoding='utf-8', newline='') as f:
            w = csv.writer(f)
            if not exists:
                w.writerow(['md5', 'latex', 'source', 'reviewer', 'date'])
            for k, v in added:
                w.writerow([k, v, source, 'batch-agent', '2026-12-07'])
    return added, skipped, conflicts, backup


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('root')
    ap.add_argument('--eq-map', default=os.path.join(TOOLS, 'equations.csv'))
    ap.add_argument('--no-reconvert', action='store_true')
    ap.add_argument('--workers', type=int, default=4)
    args = ap.parse_args()
    root = os.path.abspath(args.root)
    corpus = os.path.join(root, 'corpus')
    eq_path = os.path.abspath(args.eq_map)
    audit = os.path.join(os.path.dirname(eq_path), 'equations.audit.csv')

    queue = {}
    qp = os.path.join(corpus, 'review_queue.csv')
    if os.path.exists(qp):
        with open(qp, encoding='utf-8-sig', newline='') as f:
            for r in csv.DictReader(f):
                queue[r['id']] = r
    reviews = load_reviews(corpus)
    corrections = load_corrections(corpus)

    docs = []
    for spec in sorted(os.listdir(root)):
        d = os.path.join(root, spec)
        if not os.path.isdir(d) or spec == 'corpus':
            continue
        for f in sorted(os.listdir(d)):
            if f.lower().endswith('.docx') and not f.startswith('~$'):
                docs.append((spec, d, os.path.join(d, f)))

    delta, unresolved, summary = [], [], {'match': 0, 'mismatch': 0,
                                           'uncertain': 0, 'missing': 0}
    for qid, q in queue.items():
        rev = reviews.get(qid)
        if rev is None:
            summary['missing'] += 1
            unresolved.append({'id': qid, 'kind': q['kind'], 'reason': 'missing verdict'})
            continue
        verdict = rev.get('verdict', 'uncertain')
        summary[verdict] = summary.get(verdict, 0) + 1
        latex = (rev.get('latex') or '').strip()
        if qid.lower() in corrections:
            latex = corrections[qid.lower()]
        if q['kind'] in ('mtef', 'image'):
            if verdict == 'match' and not latex:
                latex = (q.get('latex') or '').strip()
            if verdict in ('match', 'mismatch') and latex:
                delta.append((q['md5'].strip().lower(), latex))
            else:
                unresolved.append({'id': qid, 'kind': q['kind'], 'verdict': verdict,
                                   'differences': rev.get('differences', [])})
        else:
            if verdict != 'match':
                unresolved.append({'id': qid, 'kind': q['kind'], 'verdict': verdict,
                                   'differences': rev.get('differences', [])})

    # The review queue dedupes by MTEF stream hash, so only one display-image
    # md5 per stream is reviewed and only that md5 would be added above.  Add
    # the accepted LaTeX for every other md5 whose OLE stream is identical,
    # otherwise those occurrences stay images after re-conversion.
    hash_latex = {}
    for qid, q in queue.items():
        if q.get('kind') != 'mtef' or not q.get('mtef_hash'):
            continue
        rev = reviews.get(qid)
        if rev is None:
            continue
        verdict = rev.get('verdict', 'uncertain')
        latex = (corrections.get(qid.lower()) or rev.get('latex') or q.get('latex') or '').strip()
        if verdict in ('match', 'mismatch') and latex:
            hash_latex[q['mtef_hash']] = latex
    if hash_latex:
        mapped = {k for k, _ in read_csv_map(eq_path)}
        have = {k for k, _ in delta}
        added_prop = 0
        for md5, h in md5_hash_map(docs).items():
            if h in hash_latex and md5 not in mapped and md5 not in have:
                delta.append((md5, hash_latex[h]))
                have.add(md5)
                added_prop += 1
        if added_prop:
            log('variant propagation: +%d md5' % added_prop)

    added, skipped, conflicts, backup = merge_into_eqmap(
        eq_path, delta, audit, os.path.basename(root) + '/batch')
    log('delta=%d added=%d skipped=%d conflicts=%d backup=%s' % (
        len(delta), len(added), skipped, len(conflicts), backup))

    # re-convert + validate every document
    if not args.no_reconvert:
        def redo(job):
            spec, d, p = job
            stem = os.path.splitext(os.path.basename(p))[0]
            work = os.path.join(d, stem + '_work')
            md = os.path.join(d, stem + '_docx2md.md')
            os.makedirs(work, exist_ok=True)
            rc, msg = run([PY, '-I', os.path.join(TOOLS, 'docx2md.py'), p, md,
                           '--eq-map', eq_path])
            ok = rc == 0
            if ok:
                run([PY, '-I', os.path.join(TOOLS, 'validate.py'), p, md,
                     '--eq-map', eq_path, '--json', os.path.join(work, 'validation.json')])
                run([PY, '-I', os.path.join(TOOLS, 'lint_md.py'), md,
                     '--json', os.path.join(work, 'lint.json')])
            return {'spec': spec, 'stem': stem, 'ok': ok, 'md': md, 'work': work}
        conv = []
        with ThreadPoolExecutor(max_workers=max(1, args.workers)) as ex:
            futs = [ex.submit(redo, j) for j in docs]
            for fu in as_completed(futs):
                conv.append(fu.result())
        conv.sort(key=lambda r: (r['spec'], r['stem']))
    else:
        conv = [{'spec': s, 'stem': os.path.splitext(os.path.basename(p))[0],
                 'ok': True, 'md': os.path.join(d, os.path.splitext(os.path.basename(p))[0] + '_docx2md.md'),
                 'work': os.path.join(d, os.path.splitext(os.path.basename(p))[0] + '_work')}
                for s, d, p in docs]

    # per-document acceptance + corpus overview
    accdir = os.path.join(corpus, 'acceptance')
    os.makedirs(accdir, exist_ok=True)
    rows = []
    for c in conv:
        v = {}
        l = {}
        try:
            v = json.load(open(os.path.join(c['work'], 'validation.json'), encoding='utf-8'))
        except Exception:
            pass
        try:
            l = json.load(open(os.path.join(c['work'], 'lint.json'), encoding='utf-8'))
        except Exception:
            pass
        lines = ['# %s 验收摘要' % c['stem'], '',
                 '- 转换：%s' % ('✅' if c['ok'] else '❌'),
                 '- 结构校验：%s' % ('✅' if v.get('pass') else '❌'),
                 '- lint findings：%d' % len(l.get('findings', [])), '']
        if v.get('gates'):
            g = v['gates']
            lines.append('| 门禁 | 结果 |')
            lines.append('|---|---|')
            for k, val in g.items():
                lines.append('| %s | %s |' % (k, '✅' if val.get('pass') else '❌'))
            lines.append('')
        open(os.path.join(accdir, c['stem'] + '.md'), 'w', encoding='utf-8').write('\n'.join(lines))
        rows.append({'doc': c['spec'] + '/' + c['stem'], 'ok': c['ok'],
                     'validation': bool(v.get('pass')),
                     'lint': len(l.get('findings', []))})

    out = ['# %s 批量验收总览' % os.path.basename(root), '',
           '- 文档数：%d' % len(rows),
           '- 复核队列：%s' % json.dumps(summary, ensure_ascii=False),
           '- 新增映射：%d（跳过 %d，冲突 %d）' % (len(added), skipped, len(conflicts)),
           '- 未处理：%d' % len(unresolved), '',
           '| 文档 | 转换 | 结构校验 | lint |', '|---|---|---|---|']
    for r in rows:
        out.append('| %s | %s | %s | %d |' % (
            r['doc'], '✅' if r['ok'] else '❌',
            '✅' if r['validation'] else '❌', r['lint']))
    open(os.path.join(corpus, '验收总览.md'), 'w', encoding='utf-8').write('\n'.join(out))
    json.dump(unresolved, open(os.path.join(corpus, 'unresolved.json'), 'w',
                               encoding='utf-8'), ensure_ascii=False, indent=1)
    json.dump({'summary': summary, 'added': len(added), 'skipped': skipped,
               'conflicts': conflicts, 'docs': rows, 'unresolved': len(unresolved)},
              open(os.path.join(corpus, 'finalize_report.json'), 'w',
                   encoding='utf-8'), ensure_ascii=False, indent=1)
    log('summary %s unresolved=%d' % (json.dumps(summary), len(unresolved)))
    log('overview -> %s' % os.path.join(corpus, '验收总览.md'))


if __name__ == '__main__':
    main()
