#!/usr/bin/env python3
"""Write verdicts for OMML duplicates that point at a reviewed representative.

Run after review agents have written corpus/reviews/review_*.json.  Each
duplicate gets the representative's verdict (same document, same LaTeX), and
the evidence names the representative so the mapping is auditable.

Usage: python -I dup_verdicts.py <root>
Writes: <root>/corpus/reviews/review_ZZ_dupes.json
"""
import json, glob, os, sys

root = os.path.abspath(sys.argv[1])
corpus = os.path.join(root, 'corpus')
dupes = json.load(open(os.path.join(corpus, 'omml_dupes.json'), encoding='utf-8'))
if not dupes:
    print('no duplicates')
    sys.exit(0)

verd = {}
for f in sorted(glob.glob(os.path.join(corpus, 'reviews', 'review_*.json'))):
    if f.endswith('review_ZZ_dupes.json'):
        continue
    try:
        data = json.load(open(f, encoding='utf-8'))
    except Exception:
        continue
    for r in data:
        verd[r.get('id')] = r

out, missing = [], 0
for dup, rep in dupes.items():
    r = verd.get(rep)
    if r is None:
        out.append({'id': dup, 'kind': 'omml', 'verdict': 'uncertain',
                    'differences': ['representative %s was not reviewed' % rep],
                    'evidence': 'duplicate of %s (unreviewed)' % rep})
        missing += 1
        continue
    out.append({'id': dup, 'kind': 'omml', 'verdict': r.get('verdict', 'uncertain'),
                'differences': r.get('differences', []),
                'evidence': 'duplicate of %s (identical LaTeX, same document)' % rep})

p = os.path.join(corpus, 'reviews', 'review_ZZ_dupes.json')
with open(p, 'w', encoding='utf-8') as fh:
    json.dump(out, fh, ensure_ascii=False, indent=1)
print('dupes=%d written, representatives unreviewed=%d -> %s' % (len(out), missing, p))
