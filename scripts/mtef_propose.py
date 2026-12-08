#!/usr/bin/env python3
"""Generate deterministic MTEF -> LaTeX proposals for equation review.

This is the 工序 3 proposal generator: instead of asking an agent to read the
rendered equation image and hand-write LaTeX, the parser derives LaTeX from
the Equation Native binary.  The agent then only *reviews* the proposal
against the image.  Nothing is merged automatically.

Outputs (under --outdir):
  mtef_proposals.csv   md5,latex          (only formulas absent from --eq-map)
  mtef_check.csv       md5,status,expected,actual  (all mapped formulas)

`mtef_proposals.csv` is directly consumable by merge_eq.py.

Usage:
  python -I mtef_propose.py <docx> --eq-map equations.csv --outdir <WORK>/eq_work
"""
import sys
import os
import csv
import argparse

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from mtef_compare import iter_objects, parse_ole, load_eq_map, canon
from mtef2latex import parse_mtef, render_sequence


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except AttributeError:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--eq-map', required=True)
    ap.add_argument('--outdir', required=True)
    ap.add_argument('--conflicts', default='',
                    help='adjudicated OLE/display conflicts; decision=display '
                         'is reported as override')
    args = ap.parse_args(argv)

    overrides = set()
    if args.conflicts and os.path.exists(args.conflicts):
        with open(args.conflicts, encoding='utf-8-sig', newline='') as f:
            for row in csv.DictReader(f):
                if (row.get('decision') or '').strip().lower() == 'display':
                    overrides.add((row.get('md5') or '').strip().lower())

    os.makedirs(args.outdir, exist_ok=True)
    eqmap = load_eq_map(args.eq_map)
    proposals = []
    checks = []
    seen = set()
    counts = {'unique': 0, 'proposed': 0, 'exact': 0, 'equiv': 0,
              'override': 0, 'mismatch': 0, 'error': 0}
    for ole, md5, _ in iter_objects(args.docx):
        if md5 in seen:
            continue
        seen.add(md5)
        counts['unique'] += 1
        try:
            recs, version = parse_mtef(parse_ole(ole))
            latex = render_sequence(recs)
            status = 'ok'
        except Exception as e:                       # noqa: BLE001
            latex = ''
            status = 'error: %s: %s' % (type(e).__name__, e)
            version = '?'

        expected = eqmap.get(md5)
        if expected is None:
            proposals.append({'md5': md5, 'latex': latex, 'version': version,
                              'status': status})
            counts['proposed'] += 1
        else:
            if status != 'ok':
                verdict = 'error'
            elif latex == expected:
                verdict = 'exact'
            elif canon(latex) == canon(expected):
                verdict = 'equiv'
            elif md5 in overrides:
                verdict = 'override'
            else:
                verdict = 'mismatch'
            counts[verdict] += 1
            checks.append({'md5': md5, 'status': verdict, 'version': version,
                           'expected': expected, 'actual': latex})

    prop_path = os.path.join(args.outdir, 'mtef_proposals.csv')
    with open(prop_path, 'w', encoding='utf-8', newline='') as f:
        w = csv.writer(f)
        w.writerow(['# md5', 'latex'])
        for p in proposals:
            if p['latex']:
                w.writerow([p['md5'], p['latex']])

    meta_path = os.path.join(args.outdir, 'mtef_proposals_meta.csv')
    with open(meta_path, 'w', encoding='utf-8', newline='') as f:
        w = csv.DictWriter(f, fieldnames=['md5', 'version', 'status', 'latex'])
        w.writeheader()
        w.writerows(proposals)

    check_path = os.path.join(args.outdir, 'mtef_check.csv')
    with open(check_path, 'w', encoding='utf-8', newline='') as f:
        w = csv.DictWriter(f, fieldnames=['md5', 'status', 'version',
                                          'expected', 'actual'])
        w.writeheader()
        w.writerows(checks)

    print('unique=%(unique)d proposed=%(proposed)d '
          'exact=%(exact)d equiv=%(equiv)d override=%(override)d '
          'mismatch=%(mismatch)d error=%(error)d' % counts)
    print('proposals -> %s' % prop_path)
    print('check     -> %s' % check_path)
    return 0


if __name__ == '__main__':
    sys.exit(main())
