#!/usr/bin/env python3
"""Collapse duplicate OMML review items (same document + same LaTeX).

3GPP specs repeat the same equation dozens of times.  Reviewing each copy
costs the same as reviewing a new formula but adds no information beyond what
the representative already established, so keep one representative per
(stem, latex) and record the rest as duplicates of it.

Usage: python -I dedupe_omml.py <root>
Writes: <root>/corpus/omml_dupes.json  {duplicate_id: representative_id}
Rewrites assignments in place (omml kind only).
"""
import json, glob, os, sys

PER_SHEET = 8

root = os.path.abspath(sys.argv[1])
corpus = os.path.join(root, 'corpus')
adir = os.path.join(corpus, 'assignments')

dupes_path = os.path.join(corpus, 'omml_dupes.json')
dupes = {}
if os.path.exists(dupes_path):
    # re-running must not lose the mapping established earlier
    dupes = json.load(open(dupes_path, encoding='utf-8'))
seen = {}
files = sorted(glob.glob(os.path.join(adir, 'assign_*.json')))
packed = []
for f in files:
    d = json.load(open(f, encoding='utf-8'))
    if d.get('kind') != 'omml':
        continue
    os.remove(f)
    for it in d['items']:
        tex = (it.get('latex') or '').strip()
        stem = it['id'].rsplit('-O', 1)[0]
        if not tex:
            packed.append(it)
            continue
        key = (stem, tex)
        if key in seen:
            dupes[it['id']] = seen[key]
        else:
            seen[key] = it['id']
            packed.append(it)

# repack evenly: dropping duplicates leaves the original files sparse
for i in range(0, len(packed), PER_SHEET):
    chunk = packed[i:i + PER_SHEET]
    p = os.path.join(adir, 'assign_omml_%03d.json' % (i // PER_SHEET))
    with open(p, 'w', encoding='utf-8') as fh:
        json.dump({'assignment': 'AO%03d' % (i // PER_SHEET), 'kind': 'omml',
                   'items': chunk}, fh, ensure_ascii=False, indent=1)

with open(os.path.join(corpus, 'omml_dupes.json'), 'w', encoding='utf-8') as fh:
    json.dump(dupes, fh, ensure_ascii=False, indent=1)
print('omml representatives=%d duplicates=%d files=%d'
      % (len(seen), len(dupes), (len(packed) + PER_SHEET - 1) // PER_SHEET))
