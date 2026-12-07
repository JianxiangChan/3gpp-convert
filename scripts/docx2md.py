#!/usr/bin/env python3
"""3GPP .docx -> Markdown converter.

Design goals (vs. PDF-based parsers):
  * every table is emitted, as HTML, with rowspan/colspan preserved
  * Word "heading N" styles -> ATX headings
  * table captions (style "TH") kept as bold lines
  * images extracted to <out>_media/, legacy Equation.3 objects marked
  * headers/footers never appear (they live in separate parts)

Usage:
    python docx2md.py input.docx output.md
"""
import sys, os, re, zipfile, html, hashlib, subprocess
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
V = '{urn:schemas-microsoft-com:vml}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
PR = '{http://schemas.openxmlformats.org/package/2006/relationships}'


def esc(s):
    return html.escape(s, quote=False)


# Symbol font (0x20-0x7E) -> Unicode; Word stores these as U+F0xx private-use
# code points with w:rFonts="Symbol" (e.g. F044 = U+0394 GREEK CAPITAL DELTA)
_SYMBOL = (
    " !∀#∃%&∋()∗+,−./0123456789:;<=>?"
    "≅ΑΒΧΔΕΦΓΗΙϑ"
    "ΚΛΜΝΟΠΘΡΣΤΥ"
    "ςΩΞΨΖ[∴]⊥_‾"
    "αβχδεφγηιϕ"
    "κλμνοπθρστυ"
    "ϖωξψζ{|}∼"
)


def map_font_text(s, font):
    if 'symbol' not in (font or '').lower():
        return s
    out = []
    for c in s:
        o = ord(c)
        if 0xF020 <= o <= 0xF07E:
            out.append(_SYMBOL[o - 0xF020])
        else:
            out.append(c)
    return ''.join(out)


def text_of(el):
    return ''.join(t.text or '' for t in el.iter(W + 't'))


def style_names(z):
    st = ET.fromstring(z.read('word/styles.xml'))
    m, based, outline = {}, {}, {}
    for s in st.iter(W + 'style'):
        sid = s.get(W + 'styleId')
        nm = s.find(W + 'name')
        m[sid] = nm.get(W + 'val') if nm is not None else ''
        b = s.find(W + 'basedOn')
        based[sid] = b.get(W + 'val') if b is not None else None
        ppr = s.find(W + 'pPr')
        ol = ppr.find(W + 'outlineLvl') if ppr is not None else None
        outline[sid] = int(ol.get(W + 'val')) if ol is not None else None
    return m, based, outline


def heading_level(sid, names, based):
    """Follow basedOn chain; a style counts as a heading if any ancestor
    is 'heading N'.  3GPP uses styles like 'H6' based on 'heading 6'."""
    seen = set()
    while sid and sid not in seen:
        seen.add(sid)
        m = re.match(r'heading\s*(\d)', (names.get(sid) or '').lower())
        if m:
            return min(int(m.group(1)), 6)
        sid = based.get(sid)
    return None


ROMAN = ['', 'i', 'ii', 'iii', 'iv', 'v', 'vi', 'vii', 'viii', 'ix', 'x']


def fmt_num(v, fmt):
    if fmt == 'lowerLetter':
        return chr(ord('a') + (v - 1) % 26)
    if fmt == 'upperLetter':
        return chr(ord('A') + (v - 1) % 26)
    if fmt == 'lowerRoman':
        return ROMAN[v] if 0 < v < len(ROMAN) else str(v)
    if fmt == 'upperRoman':
        return ROMAN[v].upper() if 0 < v < len(ROMAN) else str(v)
    if fmt == 'decimalEnclosedCircle' and 1 <= v <= 20:
        return chr(0x2460 + v - 1)
    return str(v)


class Numbering:
    """Minimal Word list-numbering resolver (decimal/letter/roman/bullet)."""

    def __init__(self, z):
        self.num2abs, self.lvls, self.counters = {}, {}, {}
        try:
            num = ET.fromstring(z.read('word/numbering.xml'))
        except KeyError:
            return
        for a in num.iter(W + 'abstractNum'):
            d = {}
            for lvl in a.findall(W + 'lvl'):
                f = lvl.find(W + 'numFmt')
                t = lvl.find(W + 'lvlText')
                s = lvl.find(W + 'start')
                d[int(lvl.get(W + 'ilvl'))] = (
                    f.get(W + 'val') if f is not None else 'decimal',
                    t.get(W + 'val') if t is not None else '%1.',
                    int(s.get(W + 'val')) if s is not None else 1)
            self.lvls[a.get(W + 'abstractNumId')] = d
        for n in num.findall(W + 'num'):
            an = n.find(W + 'abstractNumId')
            if an is not None:
                self.num2abs[n.get(W + 'numId')] = an.get(W + 'val')

    def label(self, numId, ilvl):
        absid = self.num2abs.get(numId)
        if absid is None or absid not in self.lvls:
            return None
        lv = self.lvls[absid]
        if ilvl not in lv:
            return None
        c = self.counters.setdefault(numId, {})
        if ilvl not in c:
            c[ilvl] = lv[ilvl][2] - 1
        c[ilvl] += 1
        for k in [k for k in c if k > ilvl]:
            del c[k]
        fmt, text, _ = lv[ilvl]
        if fmt == 'bullet':
            return ('  ' * ilvl) + '- '
        def rep(m):
            k = int(m.group(1)) - 1
            v = c.get(k, lv.get(k, ('decimal', '', 1))[2])
            return fmt_num(v, lv.get(k, ('decimal',))[0])
        return ('  ' * ilvl) + re.sub(r'%(\d)', rep, text) + ' '

def rels(z):
    m = {}
    for r in ET.fromstring(z.read('word/_rels/document.xml.rels')):
        m[r.get('Id')] = (r.get('Target') or '', r.get('Type') or '')
    return m


def wmf_to_png(src, dst, scale=2):
    """Render a WMF/EMF to PNG via Windows GDI+ (System.Drawing).

    WMF is a vector format that references fonts; rendering on the same
    Windows box keeps it faithful, and PNG is what Markdown can display.
    """
    if os.name != 'nt':
        return False
    q = lambda p: "'" + p.replace("'", "''") + "'"
    ps = (
        "Add-Type -AssemblyName System.Drawing; "
        "$i=[System.Drawing.Image]::FromFile(%s); "
        "$w=[int]($i.Width*%d); $h=[int]($i.Height*%d); "
        "$b=New-Object System.Drawing.Bitmap -ArgumentList $w,$h; "
        "$g=[System.Drawing.Graphics]::FromImage($b); "
        "$g.Clear([System.Drawing.Color]::White); "
        "$g.DrawImage($i,0,0,$w,$h); "
        "$b.Save(%s,[System.Drawing.Imaging.ImageFormat]::Png); "
        "$g.Dispose();$b.Dispose();$i.Dispose()"
    ) % (q(os.path.abspath(src)), scale, scale, q(os.path.abspath(dst)))
    try:
        r = subprocess.run(['powershell', '-NoProfile', '-NonInteractive', '-Command', ps],
                           capture_output=True, timeout=60)
        return r.returncode == 0 and os.path.exists(dst) and os.path.getsize(dst) > 0
    except Exception:
        return False


class Conv:
    def __init__(self, path, outmd, eqmap=None):
        self.z = zipfile.ZipFile(path)
        self.names, self.based, self.outline = style_names(self.z)
        self.num = Numbering(self.z)
        self.rels = rels(self.z)
        self.outdir = os.path.dirname(os.path.abspath(outmd))
        self.mediadir = os.path.join(self.outdir, os.path.splitext(os.path.basename(outmd))[0] + '_media')
        self.mediacount = 0
        self.last_heading_num = ''
        self.img_cache = {}
        self.eqmap = eqmap or {}

    # ---------- inline ----------
    def runs(self, el):
        out = []
        for ch in el:
            if ch.tag in (W + 'r',):
                out.append(self.run(ch))
            elif ch.tag == W + 'hyperlink':
                inner = ''.join(self.run(r) for r in ch.findall(W + 'r'))
                out.append(inner)
            elif ch.tag == W + 'ins':
                out.extend(self.runs(ch))
            elif ch.tag == W + 'smartTag':
                out.extend(self.runs(ch))
        return ''.join(out)

    def run(self, r):
        rpr = r.find(W + 'rPr')
        font = ''
        if rpr is not None:
            rf = rpr.find(W + 'rFonts')
            if rf is not None:
                font = rf.get(W + 'ascii') or rf.get(W + 'hAnsi') or ''
        txt = []
        for ch in r:
            if ch.tag == W + 't':
                # Literal '*' must survive: bold/italic wrappers are added below
                # with real asterisks and table cells strip them. Escape source
                # asterisks as an entity so multiplication signs are not eaten.
                txt.append(esc(map_font_text(ch.text or '', font)).replace('*', '&#42;'))
            elif ch.tag == W + 'tab':
                txt.append(' ')
            elif ch.tag == W + 'br':
                txt.append('<br/>')
            elif ch.tag == W + 'sym':
                continue
            elif ch.tag == W + 'object':
                txt.append(self.obj(ch))
            elif ch.tag == W + 'drawing':
                txt.append(self.drawing(ch))
            elif ch.tag == W + 'pict':
                txt.append(self.pict(ch))
            elif ch.tag == W + 'noBreakHyphen':
                txt.append('-')
        s = ''.join(txt)
        if not s:
            return ''
        if rpr is not None:
            va = rpr.find(W + 'vertAlign')
            if va is not None:
                s = ('<sub>%s</sub>' if va.get(W + 'val') == 'subscript' else '<sup>%s</sup>') % s
            if rpr.find(W + 'b') is not None:
                s = '**%s**' % s
            if rpr.find(W + 'i') is not None:
                s = '*%s*' % s
        return s

    def drawing(self, d):
        blip = d.find('.//' + A + 'blip')
        if blip is None:
            return ''
        return self.emit_image(blip.get(R + 'embed'))

    def pict(self, p):
        im = p.find('.//' + V + 'imagedata')
        if im is None:
            return ''
        return self.emit_image(im.get(R + 'id'))

    def obj(self, o):
        """Legacy OLE object (e.g. Equation.3).

        If the rendered picture's content hash is in --eq-map, emit LaTeX;
        otherwise keep the rendered picture.
        """
        im = o.find('.//' + V + 'imagedata')
        if im is None:
            return '[EQUATION-IMAGE]'
        rid = im.get(R + 'id')
        data = self._img_bytes(rid)
        if data:
            latex = self.eqmap.get(hashlib.md5(data).hexdigest())
            if latex:
                return '$%s$' % latex
        s = self.emit_image(rid)
        return s if s else '[EQUATION-IMAGE]'

    def _img_bytes(self, rid):
        tgt = self.rels.get(rid, ('', ''))[0]
        if not tgt:
            return None
        try:
            return self.z.read('word/' + tgt.lstrip('/'))
        except KeyError:
            return None

    def emit_image(self, rid):
        tgt = self.rels.get(rid, ('', ''))[0]
        if not tgt:
            return ''
        try:
            data = self.z.read('word/' + tgt.lstrip('/'))
        except KeyError:
            return ''
        # dedupe by content: 3GPP docs repeat the same formula image dozens of times
        key = hashlib.md5(data).hexdigest()
        if key in self.img_cache:
            return self.img_cache[key]
        os.makedirs(self.mediadir, exist_ok=True)
        self.mediacount += 1
        ext = (os.path.splitext(tgt)[1] or '.png').lower()
        name = 'img%04d%s' % (self.mediacount, ext)
        dst = os.path.join(self.mediadir, name)
        # WMF/EMF are not viewable in Markdown: render to PNG while we still
        # have the original vector data (and the fonts it references).
        if ext in ('.wmf', '.emf'):
            src = dst + ext
            with open(src, 'wb') as f:
                f.write(data)
            name = 'img%04d.png' % self.mediacount
            dst = os.path.join(self.mediadir, name)
            if not wmf_to_png(src, dst):
                name = 'img%04d%s' % (self.mediacount, ext)
                dst = os.path.join(self.mediadir, name)
            if os.path.exists(src) and os.path.exists(dst) and src != dst:
                os.remove(src)
            elif src != dst:
                os.replace(src, dst)
        else:
            with open(dst, 'wb') as f:
                f.write(data)
        rel = os.path.relpath(dst, self.outdir).replace('\\', '/')
        link = '![image](%s)' % rel
        self.img_cache[key] = link
        return link

    # ---------- paragraph ----------
    def para(self, p):
        ppr = p.find(W + 'pPr')
        sid = ppr.find(W + 'pStyle').get(W + 'val') if ppr is not None and ppr.find(W + 'pStyle') is not None else ''
        name = (self.names.get(sid) or '').strip().lower()
        body = self.runs(p).strip()
        if not body:
            return ''
        lvl = heading_level(sid, self.names, self.based)
        if lvl:
            m0 = re.match(r'^(\d[0-9._A-Z]*?)(?=\s|[A-Z][a-z])', body)
            if m0:
                num = m0.group(1).rstrip('.')
                # in 3GPP the clause number itself encodes the depth
                lvl = min(num.count('.') + 1, 6)
                self.last_heading_num = num
            elif self.last_heading_num:
                # a few headings are Word auto-numbered; derive from previous
                parts = self.last_heading_num.split('.')
                try:
                    parts[-1] = str(int(parts[-1]) + 1)
                except ValueError:
                    pass
                else:
                    self.last_heading_num = '.'.join(parts)
                    lvl = min(len(parts), 6)
                    body = self.last_heading_num + ' ' + body
            body = re.sub(r'^([0-9][0-9._A-Z]*?)(?=[A-Z][a-z])', r'\1 ', body, count=1)
            return '#' * lvl + ' ' + body
        if name in ('th',):          # 3GPP table caption style
            body = re.sub(r'\*\*(.+?)\*\*', r'\1', body)
            body = re.sub(r'\*([^*]+)\*', r'\1', body)
            return '**' + body + '**'
        if ppr is not None and ppr.find(W + 'numPr') is not None:
            npr = ppr.find(W + 'numPr')
            nid = npr.find(W + 'numId')
            ilv = npr.find(W + 'ilvl')
            nidv = nid.get(W + 'val') if nid is not None else '0'
            lvl = int(ilv.get(W + 'val')) if ilv is not None else 0
            lab = self.num.label(nidv, lvl) if nidv not in ('0', '') else None
            return (lab if lab else '- ') + body
        if re.fullmatch(r'\$[^$]+\$', body):
            return '$$\n' + body[1:-1] + '\n$$'
        return body

    # ---------- table ----------
    def table(self, tbl):
        rows = tbl.findall(W + 'tr')
        grid = []          # grid[row] = list of cell dicts
        col_owner = {}     # col -> (row_idx, cell dict)
        for tr in rows:
            cur = []
            col = 0
            for tc in tr.findall(W + 'tc'):
                tcpr = tc.find(W + 'tcPr')
                span = 1
                vm = None
                if tcpr is not None:
                    gs = tcpr.find(W + 'gridSpan')
                    if gs is not None:
                        span = int(gs.get(W + 'val'))
                    v = tcpr.find(W + 'vMerge')
                    if v is not None:
                        vm = v.get(W + 'val') or 'continue'
                if vm == 'continue' and col in col_owner:
                    _, cell = col_owner[col]
                    cell['rowspan'] += 1
                    col += span
                    continue
                paras = [self.para(p) for p in tc.findall(W + 'p')]
                inner = '<br/>'.join([x for x in paras if x])
                inner = inner.replace('**', '')
                inner = re.sub(r'\*([^*]+)\*', r'\1', inner)
                cell = {'html': inner, 'colspan': span, 'rowspan': 1}
                cur.append(cell)
                for c in range(col, col + span):
                    col_owner[c] = (len(grid), cell)
                col += span
            grid.append(cur)

        out = ['<table>']
        for row in grid:
            out.append('<tr>' + ''.join(
                '<td%s%s>%s</td>' % (
                    ' colspan="%d"' % c['colspan'] if c['colspan'] > 1 else '',
                    ' rowspan="%d"' % c['rowspan'] if c['rowspan'] > 1 else '',
                    c['html']) for c in row) + '</tr>')
        out.append('</table>')
        return '\n'.join(out)

    # ---------- body ----------
    def walk(self, el):
        chunks = []
        for ch in el:
            if ch.tag == W + 'p':
                s = self.para(ch)
                if s:
                    chunks.append(s)
            elif ch.tag == W + 'tbl':
                chunks.append(self.table(ch))
            elif ch.tag == W + 'sdt':
                content = ch.find(W + 'sdtContent')
                if content is not None:
                    chunks.extend(self.walk(content))
        return chunks

    def run_all(self, outmd):
        doc = ET.fromstring(self.z.read('word/document.xml'))
        body = doc.find(W + 'body')
        md = '\n\n'.join(self.walk(body))
        md = re.sub(r'\n{3,}', '\n\n', md)
        with open(outmd, 'w', encoding='utf-8') as f:
            f.write(md)
        return md


def load_eqmap(path):
    """CSV: md5,latex  (optionally quoted). First column may be sha1-like hex."""
    import csv
    m = {}
    with open(path, encoding='utf-8-sig', newline='') as f:
        for row in csv.reader(f):
            if len(row) < 2 or not row[0].strip() or row[0].startswith('#'):
                continue
            m[row[0].strip().lower()] = row[1].strip()
    return m


if __name__ == '__main__':
    args = [a for a in sys.argv[1:]]
    eqmap = None
    if '--eq-map' in args:
        i = args.index('--eq-map')
        eqmap = load_eqmap(args[i + 1])
        del args[i:i + 2]
    if len(args) != 2:
        print(__doc__)
        sys.exit(1)
    c = Conv(args[0], args[1], eqmap)
    md = c.run_all(args[1])
    print('tables=%d  images=%d  equations=%d  chars=%d -> %s' % (
        md.count('<table>'), c.mediacount, len(c.eqmap), len(md), args[1]))
