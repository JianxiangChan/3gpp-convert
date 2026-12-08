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
import sys, os, re, csv, zipfile, html, hashlib, subprocess
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
V = '{urn:schemas-microsoft-com:vml}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
PR = '{http://schemas.openxmlformats.org/package/2006/relationships}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'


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
        elif 0xF0A0 <= o <= 0xF0FF:
            out.append(_SYMBOL_HIGH.get(o - 0xF000, c))
        else:
            out.append(c)
    return ''.join(out)


# Adobe Symbol encoding, 0xA0-0xFF (the 0x20-0x7E range is _SYMBOL above).
# Word stores these glyphs either as U+F0xx (private use) or as the raw byte;
# both decode through this table.  Used by w:sym (e.g. w:char="F0B1" -> +-).
_SYMBOL_HIGH = {
    0xA1: 'ϒ', 0xA2: '′', 0xA3: '≤', 0xA4: '⁄',
    0xA5: '∞', 0xA6: 'ƒ', 0xA7: '♣', 0xA8: '♦',
    0xA9: '♥', 0xAA: '♠', 0xAB: '↔', 0xAC: '←',
    0xAD: '↑', 0xAE: '→', 0xAF: '↓',
    0xB0: '°', 0xB1: '±', 0xB2: '″', 0xB3: '≥',
    0xB4: '×', 0xB5: '∝', 0xB6: '∂', 0xB7: '•',
    0xB8: '÷', 0xB9: '≠', 0xBA: '≡', 0xBB: '≈',
    0xBC: '…', 0xBD: '⏐', 0xBE: '⎯', 0xBF: '↵',
    0xC0: 'ℵ', 0xC1: 'ℑ', 0xC2: 'ℜ', 0xC3: '℘',
    0xC4: '⊗', 0xC5: '⊕', 0xC6: '∅', 0xC7: '∩',
    0xC8: '∪', 0xC9: '⊃', 0xCA: '⊇', 0xCB: '⊄',
    0xCC: '⊂', 0xCD: '⊆', 0xCE: '∈', 0xCF: '∉',
    0xD0: '∠', 0xD1: '∇', 0xD2: '®', 0xD3: '©',
    0xD4: '™', 0xD5: '∏', 0xD6: '√', 0xD7: '⋅',
    0xD8: '¬', 0xD9: '∧', 0xDA: '∨', 0xDB: '⇔',
    0xDC: '⇐', 0xDD: '⇑', 0xDE: '⇒', 0xDF: '⇓',
    0xE0: '◊', 0xE1: '〈', 0xE5: '∑', 0xF2: '∫',
}

# Wingdings glyphs seen in this document family.  0xE0 renders as a right
# arrow (verified against the WPS-exported PDF: "Table X -> use Table Y").
_WINGDINGS = {0x00E0: '→', 0xF0E0: '→'}


def tex_for_md(tex):
    """Make LaTeX safe inside Markdown/HTML.

    A literal '<' or '>' in math is parsed as an HTML tag (and breaks raw
    table cells), so emit the TeX relation macros instead.  Spaces after the
    macros keep '\\ltb' from being read as one control word; math mode ignores
    them.
    """
    return tex.replace('<', '\\lt ').replace('>', '\\gt ')


# OMML (Office Math Markup, m:oMath) -> LaTeX.  Deterministic structural
# conversion; no OCR.  Covers the vocabulary used by 3GPP .docx files:
# runs, sub/superscripts, fractions, delimiters, radicals, n-ary operators,
# accents and matrices.  Unknown containers fall back to concatenating their
# children so no text is silently dropped.
_OMML_CHR = {
    ' ': '\\ ', '⋅': '\\cdot ', '∙': '\\bullet ',
    'Δ': '\\Delta ', '∆': '\\Delta ',
    'δ': '\\delta ', 'λ': '\\lambda ', 'π': '\\pi ',
    'φ': '\\varphi ', 'ϕ': '\\phi ', 'ϵ': '\\epsilon ',
    '≤': '\\le ', '≥': '\\ge ', '≈': '\\approx ',
    '∈': '\\in ', '∅': '\\emptyset ', '…': '\\ldots ',
}
_OMML_ACC = {
    '̂': 'hat', '̃': 'tilde', '̄': 'bar', '̅': 'bar',
    '̇': 'dot', '̈': 'ddot', '⃗': 'vec',
}
_OMML_DELIM = {
    '': '.', '(': '(', ')': ')', '[': '[', ']': ']', '{': '\\{', '}': '\\}',
    '⌊': '\\lfloor', '⌋': '\\rfloor', '⌈': '\\lceil',
    '⌉': '\\rceil', '|': '|',
}
_OMML_NARY = {'∑': '\\sum', '∏': '\\prod', '∫': '\\int',
              '∮': '\\oint', '⋃': '\\bigcup', '⋂': '\\bigcap'}


def omml_escape(s, spaces=False):
    out = []
    for ch in s:
        if ch == '\xa0' or (spaces and ch == ' '):
            out.append('\\ ')
        elif ch in _OMML_CHR:
            out.append(_OMML_CHR[ch])
        elif ch == '\\':
            out.append('\\backslash ')
        elif ch in '{}_%#&$^~':
            out.append('\\' + ch)
        elif ch == '<':
            out.append('\\lt ')
        elif ch == '>':
            out.append('\\gt ')
        else:
            out.append(ch)
    return ''.join(out)


def sym_text(el):
    """Decode a <w:sym w:font=... w:char=.../> run into Unicode.

    Word stores the glyph code, not the character; without this the symbol is
    silently dropped (3GPP uses it for <=, >=, +-, Delta, arrows, ...).
    """
    font = (el.get(W + 'font') or '').lower()
    raw = el.get(W + 'char') or ''
    try:
        v = int(raw, 16)
    except ValueError:
        return ''
    if 'symbol' in font:
        if 0xF020 <= v <= 0xF07E:
            return _SYMBOL[v - 0xF020]
        if 0xF0A0 <= v <= 0xF0FF:
            return _SYMBOL_HIGH.get(v - 0xF000, '')
        if 0x20 <= v <= 0x7E:
            return _SYMBOL[v - 0x20]
        return _SYMBOL_HIGH.get(v, '')
    if 'wingdings' in font:
        return _WINGDINGS.get(v, '')
    return chr(v) if 0x20 <= v <= 0x10FFFF else ''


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
    # Some legacy Equation/WMF objects report an enormous logical canvas
    # (e.g. a 16x16 matrix at 23904x9216 units).  Allocating scale*that in a
    # bitmap overflows GDI+ and the PNG is never produced, leaving a raw .wmf
    # reference that Markdown cannot display.  Cap the rendered size while
    # preserving aspect ratio; small formulas are unaffected.
    ps = (
        "Add-Type -AssemblyName System.Drawing; "
        "$i=[System.Drawing.Image]::FromFile(%s); "
        "$w=[double]$i.Width*%d; $h=[double]$i.Height*%d; "
        "$max=4000.0; "
        "if($w -gt $max){$h=$h*$max/$w; $w=$max}; "
        "if($h -gt $max){$w=$w*$max/$h; $h=$max}; "
        "$w=[int][Math]::Max($w,1); $h=[int][Math]::Max($h,1); "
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


def emphasis_delim(s):
    """Return the outer markdown emphasis delimiter of a complete span.

    run() wraps each Word run on its own, so "**A**" and "**B**" are both
    complete spans.  '***' must be tested before '**' and '*' because
    "***A***" also starts/ends with "**".
    """
    for d in ('***', '**', '*'):
        if len(s) > 2 * len(d) and s.startswith(d) and s.endswith(d):
            if d == '**' and (s.startswith('***') or s.endswith('***')):
                continue
            if d == '*' and (s.startswith('**') or s.endswith('**')):
                continue
            return d
    return None


def merge_emphasis(out, s):
    """Merge ``s`` into ``out[-1]`` when both are the same emphasis span.

    Word splits one bold phrase into several runs (rsid, proofing language,
    spell-check, ...), which would otherwise emit "**A ****B**" and make
    CommonMark show literal asterisks.  Formula/image pieces are not complete
    emphasis spans, so they naturally break the merge and are never crossed.

    Boundary spaces must stay outside the delimiters: CommonMark refuses to
    close "**... **" when the closing run is preceded by whitespace.
    """
    if not out:
        return False
    s_lead_len = len(s) - len(s.lstrip(' '))
    s_lead = s[:s_lead_len]
    s_rest = s[s_lead_len:]
    s_body = s_rest.rstrip(' ')
    s_trail = s_rest[len(s_body):]
    d = emphasis_delim(s_body)
    if not d:
        return False
    prev = out[-1]
    p_lead_len = len(prev) - len(prev.lstrip(' '))
    prev_lead = prev[:p_lead_len]
    prev_rest = prev[p_lead_len:]
    prev_body = prev_rest.rstrip(' ')
    prev_trail = prev_rest[len(prev_body):]
    if emphasis_delim(prev_body) != d:
        return False
    inner = prev_body[len(d):-len(d)] + prev_trail + s_lead + s_body[len(d):-len(d)]
    lead = inner[:len(inner) - len(inner.lstrip(' '))]
    trail = inner[len(inner.rstrip(' ')):] + s_trail
    core = inner.strip(' ')
    if not core:
        return False
    out[-1] = prev_lead + lead + d + core + d + trail
    return True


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
        self.emitted_media = set()
        self.image_ignore = set()
        self.stem = os.path.splitext(os.path.basename(path))[0]
        _ign = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            'image_ignore.csv')
        if os.path.exists(_ign):
            import csv as _csv
            with open(_ign, encoding='utf-8-sig', newline='') as f:
                for row in _csv.DictReader(f):
                    m = (row.get('md5') or '').strip().lower()
                    if not m:
                        continue
                    # A note may start with "<doc stem>: ...".  The same image
                    # bytes can occur in several specs, so an entry documented
                    # for one document must not silently drop it elsewhere.
                    note = row.get('note') or ''
                    mo = re.match(r'^\s*([A-Za-z0-9_.\-]+)\s*:\s', note)
                    if mo and mo.group(1) != self.stem:
                        continue
                    self.image_ignore.add(m)
        self.eqmap = eqmap or {}
        self.omml_skip = set()
        _ignore = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                               'omml_ignore.csv')
        if os.path.exists(_ignore):
            with open(_ignore, encoding='utf-8-sig', newline='') as f:
                for row in csv.DictReader(f):
                    k = (row.get('key') or '').strip().lower()
                    if k:
                        self.omml_skip.add(k)

    # ---------- inline ----------
    # ---------- OMML ----------
    def omml(self, el):
        body = self.omml_seq(el).strip()
        if not body:
            return ''
        return '$%s$' % tex_for_md(body)

    def omml_seq(self, el):
        if el is None:
            return ''
        out = []
        for ch in el:
            t = ch.tag
            if t in (M + 'rPr', M + 'ctrlPr') or t.endswith('Pr'):
                continue
            out.append(self.omml_node(ch))
        s = ''.join(out)
        # Word can split one number across runs with different math styles
        # ("3" roman + "0720" default) -> "\mathrm{3}0720".  Merge the single
        # roman digit back into the plain number; rendering is unchanged.
        return re.sub(r'\\mathrm\{([0-9])\}(?=[0-9])', r'\1', s)

    def omml_node(self, el):
        if el is None:
            return ''
        t = el.tag
        if t == M + 'r':
            return self._omml_run(el)
        if t == M + 't':
            return omml_escape(el.text or '')
        if t in (M + 'oMath', M + 'oMathPara', M + 'e', M + 'num', M + 'den',
                 M + 'sub', M + 'sup', M + 'deg'):
            return self.omml_seq(el)
        if t == M + 'sSub':
            return (self.omml_node(el.find(M + 'e')) + '_{' +
                    self.omml_node(el.find(M + 'sub')) + '}')
        if t == M + 'sSup':
            return (self.omml_node(el.find(M + 'e')) + '^{' +
                    self.omml_node(el.find(M + 'sup')) + '}')
        if t == M + 'sSubSup':
            return (self.omml_node(el.find(M + 'e')) + '_{' +
                    self.omml_node(el.find(M + 'sub')) + '}^{' +
                    self.omml_node(el.find(M + 'sup')) + '}')
        if t == M + 'f':
            pr = el.find(M + 'fPr')
            typ = None
            if pr is not None:
                ty = pr.find(M + 'type')
                typ = ty.get(M + 'val') if ty is not None else None
            num = self.omml_node(el.find(M + 'num'))
            den = self.omml_node(el.find(M + 'den'))
            if typ in ('lin', 'skw'):
                return '{%s}/{%s}' % (num, den)
            return '\\frac{%s}{%s}' % (num, den)
        if t == M + 'd':
            pr = el.find(M + 'dPr')
            beg, end = '(', ')'
            if pr is not None:
                b = pr.find(M + 'begChr')
                e = pr.find(M + 'endChr')
                if b is not None:
                    beg = b.get(M + 'val') or ''
                if e is not None:
                    end = e.get(M + 'val') or ''
            lb = _OMML_DELIM.get(beg, beg)
            rb = _OMML_DELIM.get(end, end)
            parts = [self.omml_node(x) for x in el.findall(M + 'e')]
            body = ' | '.join(parts) if len(parts) > 1 else ''.join(parts)
            return '\\left%s %s\\right%s' % (lb, body, rb)
        if t == M + 'rad':
            pr = el.find(M + 'radPr')
            hide = False
            if pr is not None:
                dh = pr.find(M + 'degHide')
                if dh is not None:
                    hide = (dh.get(M + 'val') or '1') not in ('0', 'false', 'off')
            deg = self.omml_seq(el.find(M + 'deg'))
            body = self.omml_node(el.find(M + 'e'))
            if hide or not deg.strip():
                return '\\sqrt{%s}' % body
            return '\\sqrt[%s]{%s}' % (deg, body)
        if t == M + 'nary':
            op = '\\sum'
            pr = el.find(M + 'naryPr')
            if pr is not None:
                c = pr.find(M + 'chr')
                if c is not None:
                    op = _OMML_NARY.get(c.get(M + 'val') or '', op)
            sub = self.omml_node(el.find(M + 'sub'))
            sup = self.omml_node(el.find(M + 'sup'))
            body = self.omml_node(el.find(M + 'e'))
            s = op
            if sub:
                s += '_{%s}' % sub
            if sup:
                s += '^{%s}' % sup
            return s + ' ' + body
        if t == M + 'acc':
            cmd = 'hat'
            pr = el.find(M + 'accPr')
            if pr is not None:
                c = pr.find(M + 'chr')
                if c is not None:
                    cmd = _OMML_ACC.get(c.get(M + 'val') or '', 'hat')
            return '\\%s{%s}' % (cmd, self.omml_node(el.find(M + 'e')))
        if t == M + 'm':
            rows = []
            for mr in el.findall(M + 'mr'):
                rows.append(' & '.join(self.omml_node(e)
                                       for e in mr.findall(M + 'e')))
            return '\\begin{matrix}%s\\end{matrix}' % ' \\\\ '.join(rows)
        # unknown container: keep all text, never drop silently
        return self.omml_seq(el)

    def _omml_run(self, r):
        rpr = r.find(M + 'rPr')
        sty = None
        if rpr is not None:
            st = rpr.find(M + 'sty')
            if st is not None:
                sty = st.get(M + 'val')
        text = ''.join(t.text or '' for t in r.findall(M + 't'))
        if not text:
            return ''
        s = omml_escape(text, spaces=(sty in ('p', 'b', 'bi')))
        if sty == 'p':
            return '\\mathrm{%s}' % s
        if sty == 'b':
            return '\\mathbf{%s}' % s
        if sty == 'bi':
            return '\\boldsymbol{%s}' % s
        return s

    def _omml_ignored(self, root, m):
        if not self.omml_skip:
            return False
        txt = ''.join(t.text or '' for t in root.iter(W + 't'))
        key = hashlib.md5((txt + '|' + ET.tostring(m, encoding='unicode')).encode('utf-8')).hexdigest()
        return key in self.omml_skip

    def runs(self, el, root=None):
        root = root if root is not None else el
        out = []
        for ch in el:
            if ch.tag in (W + 'r',):
                s = self.run(ch)
            elif ch.tag == W + 'hyperlink':
                s = ''.join(self.run(r) for r in ch.findall(W + 'r'))
            elif ch.tag in (W + 'ins', W + 'smartTag', W + 'bdo',
                            W + 'dir', W + 'customXml'):
                s = ''.join(self.runs(ch, root))
            elif ch.tag == M + 'oMath':
                s = '' if self._omml_ignored(root, ch) else self.omml(ch)
            elif ch.tag == M + 'oMathPara':
                s = ' '.join(self.omml(x) for x in ch.findall(M + 'oMath')
                             if not self._omml_ignored(root, x))
            else:
                continue
            if not s:
                continue
            # Ignore trailing emphasis markers / closing sub/sup tags when
            # looking at the previous piece: "*$i$*" ends with a visible
            # formula, and "*port*" ends with a visible letter.
            prev = out[-1] if out else ''
            prev_tail = re.sub(r'(?:</?(?:sub|sup)>|\*)+$', '', prev) if prev else ''
            # An OLE formula image carries its own right-hand padding in Word;
            # adjacent text (e.g. "$N_{oc}$at antenna port") needs a literal
            # space in Markdown or the two run together. Only split when the
            # previous piece ends in a *closed* inline formula ("$...$").
            if (prev and s[0].isalnum() and prev_tail.endswith('$')
                    and not prev_tail.endswith('$$')
                    and prev_tail.count('$') % 2 == 0):
                out.append(' ')
            # The same image also carries left-hand padding: text immediately
            # before an inline formula needs a space too ("port$p$" ->
            # "port $p$").  Only when the previous visible character is a
            # letter; tight forms such as "2i" or "x$^{2}$" must stay glued.
            mopen = re.match(r'^(?:\*+)?\$([^$]*)', s)
            if (prev_tail and prev_tail[-1].isalpha() and mopen
                    and s.count('$') % 2 == 0):
                first = mopen.group(1).lstrip()
                if first and not first.startswith(('^', '_')):
                    out.append(' ')
            # Two adjacent inline formulas would render as "$A$$B$": the "$$"
            # is read as display math (breaks the cell and hides the text
            # between them).  Separate them with one space.
            if (prev and re.match(r'^(?:\*+)?\$', s) and prev_tail.endswith('$')
                    and not prev_tail.endswith('$$') and prev_tail.count('$') % 2 == 0):
                out.append(' ')
            # Merge adjacent pieces that carry the same emphasis wrapper
            # ("**A**" + "**B**" -> "**AB**"), otherwise CommonMark sees the
            # "****" boundary as literal asterisks.
            if merge_emphasis(out, s):
                continue
            out.append(s)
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
                # Page/column breaks are layout only; emitting <br/> would
                # contaminate headings (observed: "# <br/>7 Generic functions").
                if ch.get(W + 'type') not in ('page', 'column'):
                    txt.append('<br/>')
            elif ch.tag == W + 'sym':
                txt.append(esc(sym_text(ch)))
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
                # Word keeps superscript/subscript formatting on whitespace
                # runs (e.g. a superscript tab after "Note 1:", or a bold
                # subscript space left by editing).  Those carry no visible
                # content, so wrapping them yields an empty "<sup> </sup>" /
                # "<sub></sub>" that only pollutes text extraction.  Keep the
                # whitespace, drop the wrapper (and the bold/italic noise).
                if not re.sub(r'<[^>]+>', '', s).strip():
                    return s
                s = ('<sub>%s</sub>' if va.get(W + 'val') == 'subscript' else '<sup>%s</sup>') % s
            if rpr.find(W + 'b') is not None or rpr.find(W + 'i') is not None:
                # CommonMark cannot close emphasis whose content ends in
                # whitespace ("*$i$ *", "**A **"): keep boundary spaces
                # outside the markers.  Text-only spans become plain spaces.
                lead = s[:len(s) - len(s.lstrip())]
                trail = s[len(s.rstrip()):]
                core = s.strip()
                if core:
                    if rpr.find(W + 'b') is not None:
                        core = '**%s**' % core
                    if rpr.find(W + 'i') is not None:
                        core = '*%s*' % core
                    s = lead + core + trail
                else:
                    s = lead + trail
        return s

    def drawing(self, d):
        blip = d.find('.//' + A + 'blip')
        if blip is None:
            return ''
        rid = blip.get(R + 'embed')
        # Some formulas are pasted as DrawingML pictures.  If the image bytes
        # are in --eq-map, emit LaTeX (same contract as pict()/obj()).
        data = self._img_bytes(rid)
        if data:
            _h = hashlib.md5(data).hexdigest()
            if _h in self.image_ignore:
                return ''
            latex = self.eqmap.get(_h)
            if latex:
                return '$%s$' % tex_for_md(latex)
        return self.emit_image(rid)

    def pict(self, p):
        """VML picture.  Some equations are embedded as plain pictures rather
        than Equation OLE objects; if the image bytes are in --eq-map, they are
        formulas and are emitted as inline LaTeX (native pixel size of such a
        formula image is often thousands of pixels for a ~29pt glyph run)."""
        im = p.find('.//' + V + 'imagedata')
        if im is None:
            return ''
        rid = im.get(R + 'id')
        data = self._img_bytes(rid)
        if data:
            _h = hashlib.md5(data).hexdigest()
            if _h in self.image_ignore:
                return ''
            latex = self.eqmap.get(_h)
            if latex:
                return '$%s$' % tex_for_md(latex)
        return self.emit_image(rid)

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
            _h = hashlib.md5(data).hexdigest()
            if _h in self.image_ignore:
                return ''
            latex = self.eqmap.get(_h)
            if latex:
                return '$%s$' % tex_for_md(latex)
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
        if key in self.image_ignore:
            return ''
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
            src = dst                      # dst already carries the extension
            with open(src, 'wb') as f:
                f.write(data)
            png = os.path.join(self.mediadir, 'img%04d.png' % self.mediacount)
            if wmf_to_png(src, png):
                name = os.path.basename(png)
                dst = png
                try:
                    os.remove(src)
                except OSError:
                    pass
            else:
                name = os.path.basename(src)
                dst = src
        else:
            with open(dst, 'wb') as f:
                f.write(data)
        self.emitted_media.add(name)
        rel = os.path.relpath(dst, self.outdir).replace('\\', '/')
        link = '![image](%s)' % rel
        self.img_cache[key] = link
        return link

    # ---------- paragraph ----------
    def para(self, p, in_cell=False):
        ppr = p.find(W + 'pPr')
        sid = ppr.find(W + 'pStyle').get(W + 'val') if ppr is not None and ppr.find(W + 'pStyle') is not None else ''
        name = (self.names.get(sid) or '').strip().lower()
        body = self.runs(p).strip()
        if not body:
            return ''
        lvl = heading_level(sid, self.names, self.based)
        if lvl:
            # H6/heading styles are also used for labels inside table cells
            # ("Parameter", "Unit", ...).  A cell is already a structural
            # container; emitting '######' would leak literal '#' into the
            # cell text and fail the cell-text gate.
            if in_cell:
                return body
            # A Word soft line break (w:br) inside a heading is layout only.
            # Emitting "<br/>" would put it into the heading text and anchor
            # ("## <br/>4.2 Frame structure type 2"); collapse it to a space.
            body = re.sub(r'(?:\s*<br\s*/?>\s*)+', ' ', body).strip()
            # Letter-numbered clause labels (A.1, B.2.4, G.X.3) carry their own
            # number and depth; never feed them to the decimal auto-number rule.
            ma = re.match(r'^([A-Z](?:\.[A-Za-z0-9]+)+)(?=\s|[A-Z][a-z])', body)
            if ma:
                num = ma.group(1)
                self.last_heading_num = num
                lvl = min(num.count('.') + 1, 6)
                body = re.sub(r'^([A-Z](?:\.[A-Za-z0-9]+)+)(?=[A-Z][a-z])',
                              r'\1 ', body, count=1)
                return '#' * lvl + ' ' + body
            # "Annex X (normative): ..." is deliberately unnumbered; drop the
            # decimal context so the next heading cannot inherit '10.2.x'.
            if re.match(r'^Annex\s+[A-Z]', body):
                self.last_heading_num = ''
                return '#' * lvl + ' ' + body
            m0 = re.match(r'^(\d[0-9._A-Z]*?)(?=\s|[A-Z][a-z])', body)
            if m0:
                num = m0.group(1).rstrip('.')
                # in 3GPP the clause number itself encodes the depth
                lvl = min(num.count('.') + 1, 6)
                self.last_heading_num = num
            elif self.last_heading_num and ppr is not None and ppr.find(W + 'numPr') is not None:
                # Only a genuinely Word-auto-numbered heading (w:numPr) gets a
                # derived number.  Plain styled headings (Foreword, figure
                # legends, ...) must stay unnumbered.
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
        # A lone formula paragraph becomes display math at body level, but
        # inside a table cell "$$...$$" is not rendered by most Markdown
        # engines (and breaks the cell): keep it inline there.
        if not in_cell and re.fullmatch(r'\$[^$]+\$', body):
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
                    orow, cell = col_owner[col]
                    # A vMerge continuation must cover the same columns as the
                    # restart cell.  Some 3GPP tables break this invariant (the
                    # continuation has a smaller gridSpan); expanding the
                    # rowspan then invents grid area that the source does not
                    # have.  In that case keep the continuation as its own cell.
                    if cell['colspan'] == span and cell.get('col') == col:
                        # Most continuations are empty, but some 3GPP tables
                        # repeat content in the continuation cell.  Dropping
                        # it would lose text, so append it to the merged cell.
                        cparas = [self.para(p, in_cell=True) for p in tc.findall(W + 'p')]
                        extra = '<br/>'.join([x for x in cparas if x])
                        extra = extra.replace('**', '')
                        extra = re.sub(r'\*([^*]+)\*', r'\1', extra)
                        if extra:
                            cell['html'] = (cell['html'] + '<br/>' + extra
                                            if cell['html'] else extra)
                        cell['rowspan'] += 1
                        col += span
                        continue
                paras = [self.para(p, in_cell=True) for p in tc.findall(W + 'p')]
                inner = '<br/>'.join([x for x in paras if x])
                inner = inner.replace('**', '')
                inner = re.sub(r'\*([^*]+)\*', r'\1', inner)
                cell = {'html': inner, 'colspan': span, 'rowspan': 1, 'col': col}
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
        # drop media files left over from earlier runs (the equation map grows,
        # so a formula image that was emitted last time may be LaTeX now)
        if os.path.isdir(self.mediadir):
            for f in os.listdir(self.mediadir):
                if f in self.emitted_media:
                    continue
                if re.match(r'^img\d{4}(\.[A-Za-z0-9]+)+$', f, re.I):
                    try:
                        os.remove(os.path.join(self.mediadir, f))
                    except OSError:
                        pass
            if not os.listdir(self.mediadir):
                try:
                    os.rmdir(self.mediadir)
                except OSError:
                    pass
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
