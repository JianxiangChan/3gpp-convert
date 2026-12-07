#!/usr/bin/env python3
"""Merge equation proposals into a spec equation map and check coverage.

  python merge_eq.py inventory.csv out.csv proposal1.csv [proposal2.csv ...]

- inventory.csv: md5,count,...  (defines the required set)
- proposal files: md5,latex  (no header)
Writes out.csv as:  # md5,latex\\n<md5>,<latex>
Reports: covered / missing / empty-latex / conflicting duplicates.
"""
import sys, csv, os


def read_inv(path):
    with open(path, encoding='utf-8') as f:
        return [r['md5'].strip().lower() for r in csv.DictReader(f)]


def read_proposals(paths):
    m, conflicts = {}, []
    for p in paths:
        if not os.path.exists(p):
            print('WARN missing proposal file:', p)
            continue
        with open(p, encoding='utf-8-sig', newline='') as f:
            for row in csv.reader(f):
                if len(row) < 2:
                    continue
                k = row[0].strip().lower()
                v = ','.join(row[1:]).strip()
                if not k or k.startswith('#'):
                    continue
                if k in m and m[k] != v:
                    conflicts.append((k, m[k], v))
                m[k] = v
    return m, conflicts


def main():
    inv, out, props = sys.argv[1], sys.argv[2], sys.argv[3:]
    need = read_inv(inv)
    m, conflicts = read_proposals(props)
    missing = [k for k in need if k not in m]
    empty = [k for k in need if k in m and not m[k]]
    with open(out, 'w', encoding='utf-8', newline='') as f:
        w = csv.writer(f, quoting=csv.QUOTE_MINIMAL)
        w.writerow(['# md5', 'latex'])
        for k in need:
            if k in m and m[k]:
                w.writerow([k, m[k]])
    print('required=%d covered=%d missing=%d empty=%d conflicts=%d' % (
        len(need), len(need) - len(missing), len(missing), len(empty), len(conflicts)))
    for k in missing:
        print('  MISSING', k)
    for k in empty:
        print('  EMPTY  ', k)
    for k, a, b in conflicts:
        print('  CONFLICT', k, '->', repr(a), 'vs', repr(b))


if __name__ == '__main__':
    main()
