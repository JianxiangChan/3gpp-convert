#!/usr/bin/env python3
"""Splice a document's OMML pairs into corpus assignments (post-hoc).

`batch_prepare` collects OMML items only while it is running; if a document's
pairs are produced later (e.g. a failed compose fixed and re-run), its items
would be missing from the assignments.  This appends them in the same shape
`prepare_omml` uses, then re-chunks the omml assignment files.

Usage: python -I splice_omml_items.py <root> <stem> [...]
"""
import json, csv, os, sys, glob

root = os.path.abspath(sys.argv[1])
corpus = os.path.join(root, 'corpus')
adir = os.path.join(corpus, 'assignments')
per_sheet = 8

items = []
for stem in sys.argv[2:]:
    specdir = None
    for d in glob.glob(os.path.join(root, '*', stem + '_work')):
        specdir = d
    man = os.path.join(specdir, 'eq_work', 'omml_pairs', 'manifest.csv')
    with open(man, encoding='utf-8-sig', newline='') as f:
        for r in csv.DictReader(f):
            items.append({'kind': 'omml', 'id': stem + '-' + r['id'],
                          'image': r['image'], 'csv': '', 'latex': r['latex'],
                          'context': r.get('context', '')})

existing = []
for f in sorted(glob.glob(os.path.join(adir, 'assign_*.json'))):
    d = json.load(open(f, encoding='utf-8'))
    if d.get('kind') == 'omml':
        existing.extend(d['items'])
        os.remove(f)
merged = existing + items
for i in range(0, len(merged), per_sheet):
    batch = merged[i:i + per_sheet]
    p = os.path.join(adir, 'assign_omml_%03d.json' % (i // per_sheet))
    with open(p, 'w', encoding='utf-8') as fh:
        json.dump({'assignment': 'AO%03d' % (i // per_sheet), 'kind': 'omml',
                   'items': batch}, fh, ensure_ascii=False, indent=1)
print('omml items existing=%d spliced=%d total=%d files=%d'
      % (len(existing), len(items), len(merged), (len(merged) + per_sheet - 1) // per_sheet))
