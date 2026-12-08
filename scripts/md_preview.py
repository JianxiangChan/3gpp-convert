#!/usr/bin/env python3
"""Render a converted spec Markdown to a standalone, offline HTML preview.

Why: the .md keeps formulas as `$...$` (the right form for RAG/GitHub), but many
editors (incl. the VSCode built-in Markdown preview) do not render LaTeX math.
This script produces one self-contained HTML file with:

  * headings / lists / bold / italic
  * raw HTML tables from the converter (rendered as real tables)
  * inline `$...$` and display `$$...$$` -> MathJax SVG (offline, no CDN)
  * local images embedded as data URIs

Usage:
  python md_preview.py input.md output.html [--eqrender DIR]
Exit: 0 ok, 2 usage, 3 math renderer unavailable (HTML still written with raw TeX).
"""
import sys, os, re, json, base64, html, argparse, subprocess, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))

MIME = {'.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
        '.gif': 'image/gif', '.svg': 'image/svg+xml', '.webp': 'image/webp'}

CSS = '''body{margin:0;background:#f6f6f4;font-family:"Segoe UI",system-ui,sans-serif;color:#222;line-height:1.55}
article{max-width:1100px;margin:0 auto;padding:32px 40px;background:#fff;box-shadow:0 0 8px rgba(0,0,0,.08)}
h1{font-size:26px;border-bottom:2px solid #333;padding-bottom:6px}h2{font-size:21px;margin-top:28px}
h3{font-size:18px;margin-top:22px}h4{font-size:16px;margin-top:18px}h5,h6{font-size:14px;margin-top:14px}
p{margin:8px 0}ul{margin:6px 0 6px 22px;padding:0}li{margin:3px 0}
.tbl{overflow-x:auto;margin:10px 0}table{border-collapse:collapse;font-size:13px}
td,th{border:1px solid #aaa;padding:4px 7px;vertical-align:top}
.math{margin:10px 0;overflow-x:auto}svg{vertical-align:middle}img{max-width:100%;vertical-align:middle}
'''


def collect_tex(s):
    tex = set()
    for m in re.finditer(r'\$\$(.+?)\$\$', s, re.S):
        tex.add(m.group(1).strip())
    s2 = re.sub(r'\$\$.+?\$\$', '', s, flags=re.S)
    for m in re.finditer(r'(?<!\$)\$([^$\n]+)\$', s2):
        tex.add(m.group(1).strip())
    return sorted(tex)


def render_tex(texs, eqrender=None):
    """TeX list -> {tex: inline <svg>}; empty dict if node/mathjax unavailable."""
    if not texs:
        return {}
    eqrender = eqrender or os.path.join(HERE, 'eqrender')
    js = os.path.join(eqrender, 'tex2svg.js')
    if not os.path.exists(js):
        print('WARN: %s not found; formulas stay as $...$' % js, file=sys.stderr)
        return {}
    with tempfile.TemporaryDirectory() as td:
        ip, op = os.path.join(td, 'in.json'), os.path.join(td, 'out.json')
        json.dump(texs, open(ip, 'w', encoding='utf-8'))
        try:
            r = subprocess.run(['node', js, ip, op], capture_output=True, timeout=600)
        except Exception as e:
            print('WARN: cannot run node: %s' % e, file=sys.stderr)
            return {}
        if r.returncode != 0 or not os.path.exists(op):
            msg = r.stderr.decode('utf-8', 'replace')[:400]
            print('WARN: TeX renderer failed (run npm install in %s): %s' % (eqrender, msg),
                  file=sys.stderr)
            return {}
        return {x['tex']: x['svg'] for x in json.load(open(op, encoding='utf-8')) if x.get('svg')}


def _img_data(path, base):
    p = path if os.path.isabs(path) else os.path.join(base, path)
    if not os.path.exists(p):
        return None
    mime = MIME.get(os.path.splitext(p)[1].lower(), 'application/octet-stream')
    return 'data:%s;base64,%s' % (mime, base64.b64encode(open(p, 'rb').read()).decode())


def md_to_html(s, base_dir, texmap):
    def inline(x):
        ph = []

        def rmath(m):
            svg = texmap.get(m.group(1).strip(), '')
            if not svg:
                return '<code>$%s$</code>' % html.escape(m.group(1).strip())
            ph.append(svg)
            return '\x00%d\x00' % (len(ph) - 1)

        x = re.sub(r'(?<!\$)\$([^$\n]+)\$', rmath, x)
        x = re.sub(r'\*\*(.+?)\*\*', r'<strong>\1</strong>', x)
        x = re.sub(r'(?<!\*)\*([^*\n]+)\*(?!\*)', r'<em>\1</em>', x)
        for i, svg in enumerate(ph):
            x = x.replace('\x00%d\x00' % i, svg)
        return x

    def rimg(m):
        data = _img_data(m.group(2), base_dir)
        return m.group(0) if not data else '<img alt="%s" src="%s">' % (html.escape(m.group(1)), data)

    s = re.sub(r'!\[([^\]]*)\]\(([^)]+)\)', rimg, s)

    out, para, lst = [], [], []

    def flushp():
        nonlocal para
        if para:
            out.append('<p>' + inline(' '.join(para)) + '</p>')
            para = []

    def flusl():
        nonlocal lst
        if lst:
            out.append('<ul>' + ''.join('<li>' + inline(i) + '</li>' for i in lst) + '</ul>')
            lst = []

    # display math blocks: $$ / tex / $$ on their own lines
    s = re.sub(r'(?m)^\$\$\s*$', '\x01', s)
    lines = s.split('\n')
    i = 0
    while i < len(lines):
        line = lines[i]
        st = line.strip()
        if st == '\x01':
            flushp(); flusl()
            j = i + 1
            tex = []
            while j < len(lines) and lines[j].strip() != '\x01':
                tex.append(lines[j].strip())
                j += 1
            key = ' '.join(tex)
            svg = texmap.get(key, '')
            out.append('<div class="math">' + (svg or '<code>$$ %s $$</code>' % html.escape(key)) + '</div>')
            i = j + 1
            continue
        if st == '':
            flushp(); flusl(); i += 1; continue
        if st.startswith('<table>'):
            flushp(); flusl(); block = []
            while i < len(lines):
                block.append(lines[i])
                if '</table>' in lines[i]:
                    i += 1
                    break
                i += 1
            out.append('<div class="tbl">' + inline('\n'.join(block)) + '</div>')
            continue
        m = re.match(r'^(#{1,6}) (.*)$', st)
        if m:
            flushp(); flusl()
            k = len(m.group(1))
            out.append('<h%d>%s</h%d>' % (k, inline(m.group(2)), k))
            i += 1
            continue
        if st.startswith('- '):
            flushp(); lst.append(st[2:]); i += 1; continue
        if st.startswith('<br'):
            flushp(); i += 1; continue
        flusl(); para.append(st); i += 1
    flushp(); flusl()
    return '\n'.join(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('md')
    ap.add_argument('out')
    ap.add_argument('--eqrender')
    a = ap.parse_args()
    md = open(a.md, encoding='utf-8').read()
    texmap = render_tex(collect_tex(md), a.eqrender)
    body = md_to_html(md, os.path.dirname(os.path.abspath(a.md)), texmap)
    title = os.path.splitext(os.path.basename(a.md))[0]
    doc = ('<!doctype html><html><head><meta charset="utf-8"><title>%s</title>'
           '<style>%s</style></head><body><article>%s</article></body></html>'
           % (html.escape(title), CSS, body))
    open(a.out, 'w', encoding='utf-8').write(doc)
    print('wrote %s (%d bytes, %d unique formulas)' % (a.out, os.path.getsize(a.out), len(texmap)))
    return 0 if texmap or not collect_tex(md) else 3


if __name__ == '__main__':
    sys.exit(main())
