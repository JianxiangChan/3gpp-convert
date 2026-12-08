#!/usr/bin/env python3
"""MTEF (MathType Equation Format) -> LaTeX.

Primary target: MTEF v3 (Equation Editor 3.x), the format used by the legacy
3GPP 36-series .doc files.  v5 (MathType 4+) support is partial.

Binary layout (v3):
  EQNOLEFILEHDR (28 bytes, cbHdr at offset 0)
  MTEF header (5 bytes: version, platform, product, product_version,
               product_subversion) -- v5 adds a Pascal-string application key
  records; tag byte = (options << 4) | type

The parser is deliberately structural: it never looks at the rendered WMF.
Char codes are Unicode for text/Greek typefaces and Symbol-font indices for
fnSYMBOL.

Usage (debug):
  python -I mtef2latex.py equation.bin          # OLE .bin or raw MTEF
  python -I mtef2latex.py equation.bin --tree   # dump record tree
"""
import sys
import re
import struct

# ---------------------------------------------------------------- constants

# record types (low nibble of the v3 tag byte)
END, LINE, CHAR, TMPL, PILE, MATRIX, EMBELL, RULER, FONT, SIZE = range(10)
FULL, SUB, SUB2, SYM, SUBSYM = range(10, 15)

OPT_LMOVE = 0x8          # nudge follows
OPT_AUTO = 0x1           # CHAR: function-name candidate
OPT_EMBELL = 0x2         # CHAR: embellishment list follows
OPT_NULL = 0x1           # LINE: empty placeholder, no object list
OPT_RULER = 0x2          # LINE/PILE: ruler follows
OPT_LSPACE = 0x4         # LINE: line-spacing byte follows

TYPE_WORD = 0xFFFF

# typefaces (CHAR typeface byte is biased by +128)
FN_TEXT, FN_FUNCTION, FN_VARIABLE, FN_LCGREEK, FN_UCGREEK = range(1, 6)
FN_SYMBOL, FN_VECTOR, FN_NUMBER, FN_USER1, FN_USER2 = range(6, 11)
FN_MTEXTRA, FN_TEXT_FE = 11, 12

TYPE_WORD = 0xFFFF

# template selectors
TM_ANGLE, TM_PAREN, TM_BRACE, TM_BRACK, TM_BAR, TM_DBAR = range(6)
TM_FLOOR, TM_CEILING, TM_LBLB, TM_RBRB, TM_RBLB, TM_LBRP, TM_LPRB = range(6, 13)
TM_ROOT, TM_FRACT, TM_SCRIPT = 13, 14, 15
TM_UBAR, TM_OBAR = 16, 17
TM_LARROW, TM_RARROW, TM_BARROW = 18, 19, 20
TM_SINT, TM_DINT, TM_TINT, TM_SSINT, TM_DSINT, TM_TSINT = range(21, 27)
TM_UHBRACE, TM_LHBRACE = 27, 28
TM_SUM, TM_ISUM, TM_PROD, TM_IPROD, TM_COPROD, TM_ICOPROD = range(29, 35)
TM_UNION, TM_IUNION, TM_INTER, TM_IINTER = range(35, 39)
TM_LIM = 39
TM_LDIV = 40
TM_SLFRACT = 41
TM_INTOP, TM_SUMOP = 42, 43
TM_LSCRIPT = 44
TM_DIRAC = 45
TM_UARROW, TM_OARROW, TM_OARC = 46, 47, 48

# emblemishment types
EMB = {
    2: 'dot', 3: 'ddot', 4: 'tdot', 5: 'prime', 6: 'dprime', 7: 'bprime',
    8: 'tilde', 9: 'hat', 10: 'not', 11: 'rarrow', 12: 'larrow',
    13: 'barrow', 14: 'r1arrow', 15: 'l1arrow', 16: 'mbar', 17: 'obar',
    18: 'tprime', 19: 'frown', 20: 'smile',
}

# Microsoft Symbol font code -> LaTeX.  Keys are the character values stored
# in fnSYMBOL CHAR records (font indices, not Unicode).
SYMBOL_MAP = {
    0x20: ' ', 0x21: '!', 0x22: r'\forall', 0x23: '#', 0x24: r'\exists',
    0x25: r'\%', 0x26: r'\&', 0x27: r'\ni', 0x28: '(', 0x29: ')',
    0x2A: r'\ast', 0x2B: '+', 0x2C: ',', 0x2D: r'-', 0x2E: '.',
    0x2F: '/', 0x3A: ':', 0x3B: ';', 0x3C: '<', 0x3D: '=', 0x3E: '>',
    0x3F: '?', 0x40: r'\cong', 0x5B: '[', 0x5C: r'\therefore',
    0x5D: ']', 0x5E: r'\perp', 0x5F: '_', 0x60: r'\overline{\phantom{x}}',
    0x7B: r'\{', 0x7C: '|', 0x7D: r'\}', 0x7E: r'\sim',
    0xA0: r'\hspace{0.25em}', 0xA1: r'\Upsilon', 0xA2: r'\prime',
    0xA3: r'\leq', 0xA4: r'/', 0xA5: r'\infty', 0xA6: r'\mathit{f}',
    0xA7: r'\clubsuit', 0xA8: r'\diamondsuit', 0xA9: r'\heartsuit',
    0xAA: r'\spadesuit', 0xAB: r'\leftrightarrow', 0xAC: r'\leftarrow',
    0xAD: r'\uparrow', 0xAE: r'\rightarrow', 0xAF: r'\downarrow',
    0xB0: r'^\circ', 0xB1: r'\pm', 0xB2: r"'", 0xB3: r'\geq',
    0xB4: r'\times', 0xB5: r'\propto', 0xB6: r'\partial', 0xB7: r'\bullet',
    0xB8: r'\div', 0xB9: r'\neq', 0xBA: r'\equiv', 0xBB: r'\approx',
    0xBC: r'\ldots', 0xBD: r'|', 0xBE: r'-', 0xBF: r'\nwarrow',
    0xC0: r'\aleph', 0xC1: r'\Im', 0xC2: r'\Re', 0xC3: r'\wp',
    0xC4: r'\otimes', 0xC5: r'\oplus', 0xC6: r'\emptyset',
    0xC7: r'\cap', 0xC8: r'\cup', 0xC9: r'\supset', 0xCA: r'\supseteq',
    0xCB: r'\not\subset', 0xCC: r'\subset', 0xCD: r'\subseteq',
    0xCE: r'\in', 0xCF: r'\notin', 0xD0: r'\angle', 0xD1: r'\nabla',
    0xD2: r'\circledR', 0xD3: r'\copyright', 0xD4: r'\mathrm{TM}',
    0xD5: r'\prod', 0xD6: r'\surd', 0xD7: r'\cdot', 0xD8: r'\neg',
    0xD9: r'\wedge', 0xDA: r'\vee', 0xDB: r'\Leftrightarrow',
    0xDC: r'\Leftarrow', 0xDD: r'\Uparrow', 0xDE: r'\Rightarrow',
    0xDF: r'\Downarrow', 0xE0: r'\diamond', 0xE1: r'\langle',
    0xE5: r'\sum', 0xE6: r'\left\{', 0xE7: r'\mid', 0xE8: r'\right\}',
    0xE9: r'\left[', 0xEA: r'\mid', 0xEB: r'\right]',
    0xEC: r'\left\{', 0xED: r'\mid', 0xEE: r'\right\}',
    0xEF: r'\mid', 0xF2: r'\right\rfloor', 0xF3: r'\right\rangle',
    0xF4: r'\mid', 0xF5: r'\right\rangle', 0xF6: r'\right\rceil',
    0xF7: r'\mid', 0xF8: r'\right\rceil', 0xF9: r'\right\}',
    0xFA: r'\mid', 0xFB: r'\right\}',
}

GREEK = {

    0x0391: r'\Alpha', 0x0392: r'\Beta', 0x0393: r'\Gamma', 0x0394: r'\Delta',
    0x0395: r'\Epsilon', 0x0396: r'\Zeta', 0x0397: r'\Eta', 0x0398: r'\Theta',
    0x0399: r'\Iota', 0x039A: r'\Kappa', 0x039B: r'\Lambda', 0x039C: r'\Mu',
    0x039D: r'\Nu', 0x039E: r'\Xi', 0x039F: r'\Omicron', 0x03A0: r'\Pi',
    0x03A1: r'\Rho', 0x03A3: r'\Sigma', 0x03A4: r'\Tau', 0x03A5: r'\Upsilon',
    0x03A6: r'\Phi', 0x03A7: r'\Chi', 0x03A8: r'\Psi', 0x03A9: r'\Omega',
    0x03B1: r'\alpha', 0x03B2: r'\beta', 0x03B3: r'\gamma', 0x03B4: r'\delta',
    0x03B5: r'\epsilon', 0x03B6: r'\zeta', 0x03B7: r'\eta', 0x03B8: r'\theta',
    0x03B9: r'\iota', 0x03BA: r'\kappa', 0x03BB: r'\lambda', 0x03BC: r'\mu',
    0x03BD: r'\nu', 0x03BE: r'\xi', 0x03BF: r'o', 0x03C0: r'\pi',
    0x03C1: r'\rho', 0x03C2: r'\varsigma', 0x03C3: r'\sigma', 0x03C4: r'\tau',
    0x03C5: r'\upsilon', 0x03C6: r'\phi', 0x03C7: r'\chi', 0x03C8: r'\psi',
    0x03C9: r'\omega', 0x03D1: r'\vartheta', 0x03D5: r'\phi',
    0x03D6: r'\varpi', 0x03F1: r'\varrho', 0x03F5: r'\epsilon',
}

# Equation Editor 3.x stores character values as Unicode even for the
# "Symbol" style (verified on 36-series: U+2212 minus, U+22C5 dot, U+03C1
# rho).  This table covers the non-alphanumeric Unicode characters that
# occur in 3GPP equations.
UNICODE_MAP = {
    0x002D: '-', 0x2212: '-', 0x2010: '-', 0x2011: '-', 0x2013: '-',
    0x2044: '/', 0x2215: '/',
    0x00D7: r'\times', 0x00B7: r'\cdot', 0x22C5: r'\cdot',
    0x00B1: r'\pm', 0x2213: r'\mp', 0x00F7: r'\div',
    0x2264: r'\leq', 0x2265: r'\geq', 0x2260: r'\neq',
    0x2248: r'\approx', 0x2261: r'\equiv', 0x2245: r'\cong',
    0x221D: r'\propto', 0x226A: r'\ll', 0x226B: r'\gg',
    0x221E: r'\infty', 0x2202: r'\partial', 0x2207: r'\nabla',
    0x2211: r'\sum', 0x220F: r'\prod', 0x222B: r'\int',
    0x222C: r'\iint', 0x222D: r'\iiint',
    0x221A: r'\surd',
    0x230A: r'\lfloor', 0x230B: r'\rfloor',
    0x2308: r'\lceil', 0x2309: r'\rceil',
    0x27E8: r'\langle', 0x27E9: r'\rangle',
    0x3008: r'\langle', 0x3009: r'\rangle',
    0x2192: r'\rightarrow', 0x2190: r'\leftarrow',
    0x2194: r'\leftrightarrow', 0x21D2: r'\Rightarrow',
    0x21D0: r'\Leftarrow', 0x21D4: r'\Leftrightarrow',
    0x2191: r'\uparrow', 0x2193: r'\downarrow',
    0x2208: r'\in', 0x2209: r'\notin', 0x2200: r'\forall',
    0x2203: r'\exists', 0x2205: r'\emptyset',
    0x222A: r'\cup', 0x2229: r'\cap',
    0x2282: r'\subset', 0x2283: r'\supset',
    0x2286: r'\subseteq', 0x2287: r'\supseteq',
    0x00AC: r'\neg', 0x2227: r'\wedge', 0x2228: r'\vee',
    0x2220: r'\angle', 0x22A5: r'\perp',
    0x2297: r'\otimes', 0x2295: r'\oplus', 0x2296: r'\ominus',
    0x2299: r'\odot', 0x2217: r'\ast', 0x2218: r'\circ',
    0x22C6: r'\star', 0x22A2: r'\vdash', 0x22A3: r'\dashv',
    0x2026: r'\ldots', 0x22EF: r'\cdots', 0x22EE: r'\vdots',
    0x2032: r"'", 0x2033: r"''", 0x2034: r"'''",
    0x00B0: r'^\circ', 0x2103: r'^\circ\mathrm{C}',
    0x00B4: "'", 0x22F1: r'\ddots',
    0x00A0: ' ', 0x2002: ' ', 0x2003: ' ', 0x2009: ' ', 0x200A: ' ',
    0x2018: "'", 0x2019: "'", 0x201C: '"', 0x201D: '"',
    0x00BD: r'\frac{1}{2}', 0x00BC: r'\frac{1}{4}', 0x00BE: r'\frac{3}{4}',
}

# Function names written with the function style; grouped runs become the
# proper LaTeX operator so spacing and uprightness match the source.
FUNC_NAMES = {
    'sin': r'\sin', 'cos': r'\cos', 'tan': r'\tan', 'cot': r'\cot',
    'sec': r'\sec', 'csc': r'\csc', 'arcsin': r'\arcsin',
    'arccos': r'\arccos', 'arctan': r'\arctan', 'sinh': r'\sinh',
    'cosh': r'\cosh', 'tanh': r'\tanh', 'log': r'\log', 'ln': r'\ln',
    'lg': r'\lg', 'exp': r'\exp', 'lim': r'\lim', 'max': r'\max',
    'min': r'\min', 'sup': r'\sup', 'inf': r'\inf', 'det': r'\det',
    'dim': r'\dim', 'ker': r'\ker', 'arg': r'\arg', 'deg': r'\deg',
    'gcd': r'\gcd', 'Pr': r'\Pr', 'mod': r'\mathrm{mod}',
}

# fnUCGREEK in Equation Editor may store uppercase Greek as ASCII A-Z.
UC_GREEK_ASCII = {chr(0x41 + i): name for i, name in enumerate(
    [r'\Alpha', r'\Beta', r'\Gamma', r'\Delta', r'\Epsilon', r'\Zeta',
     r'\Eta', r'\Theta', r'\Iota', r'\Kappa', r'\Lambda', r'\Mu', r'\Nu',
     r'\Xi', r'\Omicron', r'\Pi', r'\Rho', None, r'\Sigma', r'\Tau',
     r'\Upsilon', r'\Phi', r'\Chi', r'\Psi', r'\Omega']) if name}
# ASCII J (0x4A) has no uppercase Greek counterpart in the Symbol font.
UC_GREEK_ASCII.pop('J', None)

LATEX_ESCAPE = {
    '\\': r'\backslash', '{': r'\{', '}': r'\}', '$': r'\$', '&': r'\&',
    '#': r'\#', '%': r'\%', '_': r'\_', '^': r'\^{}', '~': r'\tilde{}',
}


class MTEFError(Exception):
    pass


class Reader:
    __slots__ = ('d', 'p')

    def __init__(self, data, pos=0):
        self.d = data
        self.p = pos

    def eof(self):
        return self.p >= len(self.d)

    def u8(self):
        if self.p >= len(self.d):
            raise MTEFError('unexpected EOF')
        b = self.d[self.p]
        self.p += 1
        return b

    def s8(self):
        b = self.u8()
        return b - 256 if b >= 128 else b

    def u16(self):
        b = self.d[self.p:self.p + 2]
        if len(b) < 2:
            raise MTEFError('unexpected EOF')
        self.p += 2
        return b[0] | (b[1] << 8)

    def s16(self):
        v = self.u16()
        return v - 65536 if v >= 32768 else v

    def take(self, n):
        b = self.d[self.p:self.p + n]
        if len(b) < n:
            raise MTEFError('unexpected EOF')
        self.p += n
        return b


# ---------------------------------------------------------------- record tree

class Rec:
    __slots__ = ('kind', 'opts', 'data')

    def __init__(self, kind, opts=0, **data):
        self.kind = kind
        self.opts = opts
        self.data = data

    def __repr__(self):
        return 'Rec(%s, opts=%d, %r)' % (self.kind, self.opts, self.data)


def read_nudge(r):
    b = r.u8()
    if b == 128:
        r.u8()                      # second 128 marker
        dx = r.s16()
        dy = r.s16()
    else:
        dx = b - 128
        dy = r.u8() - 128
    return dx, dy


def read_uint(r):
    """MTEF v5 unsigned integer: one byte, or 255 + low + high."""
    b = r.u8()
    if b < 255:
        return b
    lo = r.u8()
    hi = r.u8()
    return lo | (hi << 8)


def skip_dimension_array(r):
    """Skip an EQN_PREFS dimension array (count + nibble stream)."""
    count = r.u8()
    while count > 0:
        b = r.u8()
        if (b >> 4) == 0xF:
            count -= 1
            if count == 0:
                break
        if (b & 0x0F) == 0xF:
            count -= 1
            if count == 0:
                break


def parse_list(r, until_end=True, v5=False):
    out = []
    while True:
        if r.eof():
            if until_end:
                raise MTEFError('EOF before END')
            break
        if r.d[r.p] == 0:
            r.u8()
            break
        out.append(parse_record(r, v5))
    return out


def parse_record(r, v5=False):
    if v5:
        kind = r.u8()
        # Only equation-structure records carry the generic option byte;
        # definition records (7-19) start their payload immediately.
        opts = r.u8() if kind in (LINE, CHAR, TMPL, PILE, MATRIX, EMBELL) else 0
    else:
        tag = r.u8()
        kind = tag & 0x0F
        opts = tag >> 4

    if kind == END:
        return Rec('end', opts)

    if kind == LINE:
        data = {}
        if opts & OPT_LMOVE:
            data['nudge'] = read_nudge(r)
        if opts & OPT_LSPACE:
            data['lspace'] = r.u16()
        if opts & OPT_RULER:
            data['ruler'] = parse_record(r, v5)
        if opts & OPT_NULL:
            data['objects'] = []
        else:
            data['objects'] = parse_list(r, v5=v5)
        return Rec('line', opts, **data)

    if kind == CHAR:
        data = {}
        if opts & OPT_LMOVE:
            data['nudge'] = read_nudge(r)
        if v5:
            data['typeface'] = r.s8()
            mt = None if (opts & 0x20) else r.u16()
            fp8 = r.u8() if (opts & 0x04) else None
            fp16 = r.u16() if (opts & 0x10) else None
            data['char'] = mt if mt is not None else (fp8 if fp8 is not None else fp16)
            data['embell'] = parse_list(r, v5=True) if (opts & 0x01) else []
        else:
            data['typeface'] = r.u8() - 128
            data['char'] = r.u16()
            data['embell'] = []
            if opts & OPT_EMBELL:
                # The embellishment list is itself an object list terminated
                # by END; each EMBELL record holds one or more codes
                # terminated by 0.  A single hat is encoded as 06 09 00 00.
                while True:
                    t = r.u8()
                    if t == 0:
                        break
                    data['embell'].extend(parse_embell_record(r, t))
        return Rec('char', opts, **data)

    if kind == TMPL:
        data = {}
        if opts & OPT_LMOVE:
            data['nudge'] = read_nudge(r)
        data['selector'] = r.u8()
        if v5:
            b1 = r.u8()
            if b1 & 0x80:
                b2 = r.u8()
                data['variation'] = (b1 & 0x7F) | (b2 << 8)
            else:
                data['variation'] = b1
            data['v5'] = True
        else:
            data['variation'] = r.u8()
        data['toptions'] = r.u8()
        data['slots'] = parse_list(r, v5=v5)
        return Rec('tmpl', opts, **data)

    if kind == PILE:
        data = {}
        if opts & OPT_LMOVE:
            data['nudge'] = read_nudge(r)
        data['halign'] = r.u8()
        data['valign'] = r.u8()
        if opts & OPT_RULER:
            data['ruler'] = parse_record(r, v5)
        data['rows'] = parse_list(r, v5=v5)
        return Rec('pile', opts, **data)

    if kind == MATRIX:
        data = {}
        if opts & OPT_LMOVE:
            data['nudge'] = read_nudge(r)
        data['valign'] = r.u8()
        data['h_just'] = r.u8()
        data['v_just'] = r.u8()
        rows = r.u8()
        cols = r.u8()
        data['rows_n'] = rows
        data['cols_n'] = cols
        data['row_parts'] = r.take(((rows + 1) * 2 + 7) // 8)
        data['col_parts'] = r.take(((cols + 1) * 2 + 7) // 8)
        data['cells'] = parse_list(r, v5=v5)
        return Rec('matrix', opts, **data)

    if kind == EMBELL:
        if opts & OPT_LMOVE:
            read_nudge(r)
        if v5:
            return Rec('embell', opts, embell=r.u8(), codes=[r.d[r.p - 1]])
        codes = []
        while True:
            b = r.u8()
            if b == 0:
                break
            codes.append(b)
        return Rec('embell', opts, embell=codes[0] if codes else 0, codes=codes)

    if kind == RULER:
        n = r.u8()
        stops = [(r.u8(), r.u16()) for _ in range(n)]
        return Rec('ruler', opts, stops=stops)

    if kind == FONT and not v5:
        tface = r.u8()
        style = r.u8()
        name = []
        while True:
            b = r.u8()
            if b == 0:
                break
            name.append(chr(b))
        return Rec('font', opts, tface=tface, style=style, name=''.join(name))

    if v5 and kind == 8:            # FONT_STYLE_DEF
        idx = read_uint(r)
        style = r.u8()
        return Rec('font_style', opts, index=idx, style=style)

    if v5 and kind == 17:           # FONT_DEF
        enc = read_uint(r)
        name = []
        while True:
            b = r.u8()
            if b == 0:
                break
            name.append(chr(b))
        return Rec('font_def', opts, enc=enc, name=''.join(name))

    if v5 and kind == 15:           # COLOR
        return Rec('color', opts, index=read_uint(r))

    if v5 and kind == 16:           # COLOR_DEF
        copt = r.u8()
        n = 4 if (copt & 0x01) else 3
        for _ in range(n):
            r.u16()
        if copt & 0x04:
            while r.u8() != 0:
                pass
        return Rec('color_def', 0)

    if v5 and kind == 18:           # EQN_PREFS
        r.u8()                      # options
        skip_dimension_array(r)     # sizes
        skip_dimension_array(r)     # spaces
        n = r.u8()                  # style count
        for _ in range(n):
            if read_uint(r):
                r.u8()              # character style
        return Rec('eqn_prefs', opts)

    if v5 and kind == 19:           # ENCODING_DEF
        while r.u8() != 0:
            pass
        return Rec('encoding_def', opts)

    if kind == SIZE:
        b = r.u8()
        if b == 101:
            size = r.u16()
            return Rec('size', opts, explicit=size)
        if b == 100:
            lsize = r.u8()
            dsize = r.s16()
            return Rec('size', opts, lsize=lsize, dsize=dsize)
        return Rec('size', opts, lsize=b, dsize=r.u8() - 128)

    if 10 <= kind <= 14:            # FULL/SUB/SUB2/SYM/SUBSYM typesize
        return Rec('typesize', opts, size=kind - 10)

    if kind >= 100:                 # FUTURE record: length-prefixed
        n = read_uint(r) if v5 else (r.u16() if kind == 100 else kind - 100)
        payload = r.take(n)
        return Rec('future', opts, payload=payload)

    raise MTEFError('unknown record type %d at %d' % (kind, r.p - 1))


def parse_embell_record(r, tag):
    """EMBELL record: tag then one or more embellishment codes, 0-terminated."""
    kind = tag & 0x0F
    opts = tag >> 4
    if kind != EMBELL:
        raise MTEFError('unexpected record %d in embellishment list' % kind)
    codes = []
    while True:
        b = r.u8()
        if b == 0:
            break
        codes.append(b)
    return [Rec('embell', opts, embell=c) for c in codes]


# ---------------------------------------------------------------- MTEF wrapper

def strip_ole_header(data):
    """Return the MTEF payload from an Equation Native stream."""
    if len(data) >= 6 and data[0] == 0x1C and data[1] == 0x00:
        cb = data[0] | (data[1] << 8)
        if cb >= 6 and cb < len(data):
            return data[cb:]
    return data


def parse_mtef(data, tree=False):
    """Parse an Equation Native stream (or bare MTEF) into a record tree."""
    data = strip_ole_header(data)
    r = Reader(data)
    if r.eof():
        raise MTEFError('empty MTEF stream')
    version = r.u8()
    if version == 1:
        pass                        # single-byte v1 header
    elif version >= 2:
        r.u8()                      # platform
        r.u8()                      # product
        r.u8()                      # product version
        r.u8()                      # product subversion
        if version >= 5:
            # v5: null-terminated application key + equation options byte
            while not r.eof() and r.u8() != 0:
                pass
            r.u8()                  # equation options
    else:
        raise MTEFError('unsupported MTEF version %d' % version)

    if version > 5:
        raise MTEFError('unsupported MTEF version %d' % version)

    return parse_list(r, until_end=False, v5=(version == 5)), version


# ---------------------------------------------------------------- LaTeX render

def latex_escape_text(s):
    return ''.join(LATEX_ESCAPE.get(c, c) for c in s)


def cmd_for_char(typeface, ch, fonts=None):
    """Return LaTeX for one CHAR, ignoring embellishments.

    MTEF v3 (Equation Editor 3.x) stores Unicode values, so the Unicode
    tables take precedence over the legacy Symbol-font-index table.
    """
    cp = ch
    if cp in UNICODE_MAP:
        return UNICODE_MAP[cp]
    if cp in GREEK:
        return GREEK[cp]
    if cp < 0x20:
        return ''
    if 0xE000 <= cp <= 0xF8FF:
        # Private-use glyphs: spacing/kerning or extensible fence pieces.
        # They are either consumed as text spacing or as template fence
        # subobjects; a stray one carries no printable content.
        return ''
    c = chr(cp)
    if c.isalnum():
        if typeface == FN_VECTOR:
            return r'\mathbf{%s}' % latex_escape_text(c)
        return latex_escape_text(c)
    if c.isspace():
        return ' '
    return latex_escape_text(c)


MTEXTRA_MAP = {
    0x20: r'\ ', 0x21: r'\prime', 0x22: r'\prime\prime', 0x23: r'\prime\prime\prime',
    0x28: r'\left(', 0x29: r'\right)', 0x2F: r'/', 0x3C: r'<', 0x3D: r'=',
    0x3E: r'>', 0x40: r'\sim', 0x41: r'\forall', 0x42: r'\exists',
    0x4A: r'\in', 0x4E: r'\notin', 0x50: r'\ni', 0x53: r'\subset',
    0x54: r'\supset', 0x55: r'\subseteq', 0x56: r'\supseteq',
    0x57: r'\otimes', 0x58: r'\oplus', 0x59: r'\cong', 0x5A: r'\perp',
}

EMBELL_MAP = {
    'dot': r'\dot', 'ddot': r'\ddot', 'tdot': r'\dddot',
    'prime': r'\prime', 'dprime': r'\prime\prime', 'tprime': r'\prime\prime\prime',
    'bprime': r'\prime', 'tilde': r'\tilde', 'hat': r'\hat',
    'not': r'\not', 'rarrow': r'\overrightarrow', 'larrow': r'\overleftarrow',
    'barrow': r'\overleftrightarrow', 'r1arrow': r'\overrightarrow',
    'l1arrow': r'\overleftarrow', 'mbar': r'\bar', 'obar': r'\overline',
    'frown': r'\overparen', 'smile': r'\overparen',
}


def render_char(rec, fonts):
    body = cmd_for_char(rec.data['typeface'], rec.data['char'], fonts)
    for e in rec.data.get('embell', []):
        name = EMB.get(e.data.get('embell'))
        if name == 'bprime':
            body = r"{}' " + body      # backward prime: fallback
        elif name in ('prime', 'dprime', 'tprime'):
            body = body + {'prime': "'", 'dprime': "''", 'tprime': "'''"}[name]
        elif name in EMBELL_MAP:
            body = '%s{%s}' % (EMBELL_MAP[name], body)
    return body


TEXT_STYLES = (FN_TEXT, FN_FUNCTION, FN_TEXT_FE)
SPACE_CODES = (0x20, 0xA0, 0x2002, 0x2003, 0x2009, 0x200A,
               0xEB02, 0xEB04, 0xEF02, 0xEF04)


def _is_text_char(o):
    """True for characters that belong to an upright text/function run."""
    if o.kind != 'char' or o.data.get('embell'):
        return False
    ch = o.data['char']
    if ch in SPACE_CODES:
        return True
    tf = o.data['typeface']
    return tf in TEXT_STYLES and ch >= 0x20 and chr(ch).isalnum()


def _render_text_run(run):
    style = None
    chars = []
    for o in run:
        ch = o.data['char']
        if ch in SPACE_CODES:
            chars.append(' ')
        else:
            if style is None:
                style = o.data['typeface']
            chars.append(chr(ch))
    s = ' '.join(''.join(chars).split())      # collapse runs, strip edges
    if not s:
        return ''
    if style == FN_FUNCTION and s in FUNC_NAMES:
        return FUNC_NAMES[s]
    if style in TEXT_STYLES:
        return r'\mathrm{%s}' % s.replace('\\', r'\backslash ').replace(' ', r'\ ')
    return latex_escape_text(s)


def _is_script_tmpl(rec):
    if rec.kind != 'tmpl':
        return False
    if rec.data.get('v5'):
        return rec.data['selector'] in (27, 28, 29)
    return rec.data['selector'] == TM_SCRIPT


def _script_slots(rec, fonts):
    vals = [_render_slot(s, fonts) for s in _slot_lines(rec)]

    def at(i):
        return vals[i] if i < len(vals) else ''

    if rec.data.get('v5'):
        sel = rec.data['selector']
        if sel == 27:
            return at(0), ''
        if sel == 28:
            return '', at(0)
        return at(0), at(1)
    var = rec.data['variation']
    if var == 0:
        return '', at(1)
    if var == 1:
        return at(0), ''
    return at(0), at(1)


def render_line(rec, fonts):
    objs = rec.data['objects']
    out = []
    i = 0
    while i < len(objs):
        o = objs[i]
        if o.kind == 'typesize':
            # MathType uses a SUB-size run followed by a script template for
            # constructs like EVM_{DMRS_i}^{2}: the run is the script base.
            # Wrap only in that pattern; elsewhere a size record is just a
            # glyph-size directive and must not create a subscript.
            if o.data.get('size') in (1, 2, 4):     # SUB, SUB2, SUBSYM
                j = i + 1
                while j < len(objs) and objs[j].kind != 'typesize':
                    j += 1
                k = j
                while k < len(objs) and objs[k].kind == 'typesize':
                    k += 1
                tmpl = objs[k] if k < len(objs) else None
                if tmpl is not None and tmpl.kind == 'tmpl' and _is_script_tmpl(tmpl):
                    run = _render_objects(objs[i + 1:j], fonts)
                    sub, sup = _script_slots(tmpl, fonts)
                    if run.strip():
                        if sub.strip() and sup.strip():
                            out.append('_{%s_{%s}}^{%s}' % (run, sub, sup))
                        elif sub.strip():
                            out.append('_{%s_{%s}}' % (run, sub))
                        elif sup.strip():
                            out.append('_{%s}^{%s}' % (run, sup))
                        else:
                            out.append('_{%s}' % run)
                        i = k + 1
                        continue
                # Not the script-base pattern: keep the run's content, just
                # ignore the size directive.
                out.append(_render_objects(objs[i + 1:j], fonts))
                i = j
                continue
            i += 1
            continue
        if _is_text_char(o):
            j = i
            while j < len(objs) and _is_text_char(objs[j]):
                j += 1
            out.append(_render_text_run(objs[i:j]))
            i = j
        else:
            out.append(render(o, fonts))
            i += 1
    return ''.join(out)


def _slot_lines(rec):
    """Return a template's renderable slots.

    A slot is normally a LINE, but a multi-line slot can be a PILE, and a
    matrix slot can be a MATRIX.  SIZE/TYPESIZE directives may appear between
    slots; they are not slots.  CHAR subobjects are operator/fence glyphs and
    are handled by the template selector, not as slots.
    """
    return [s for s in rec.data.get('slots', [])
            if s.kind in ('line', 'pile', 'matrix')]


def _slot_chars(rec):
    return [s for s in rec.data.get('slots', []) if s.kind == 'char']


def _render_slot(sl, fonts):
    if sl is None:
        return ''
    return render(sl, fonts)


V5_FENCES = {
    0: (r'\langle', r'\rangle'), 1: ('(', ')'), 2: (r'\{', r'\}'),
    3: ('[', ']'), 4: ('|', '|'), 5: (r'\|', r'\|'),
    6: (r'\lfloor', r'\rfloor'), 7: (r'\lceil', r'\rceil'),
    8: ('(', ')'),
}


def render_template_v5(rec, fonts):
    sel = rec.data['selector']
    var = rec.data['variation']
    vals = [_render_slot(s, fonts) for s in _slot_lines(rec)]

    def at(i):
        return vals[i] if i < len(vals) else ''

    if sel in V5_FENCES:
        left, right = V5_FENCES[sel]
        l = bool(var & 0x1)
        rr = bool(var & 0x2)
        if not l and not rr:        # be forgiving: no presence bits set
            l = rr = True
        return r'\left%s %s \right%s' % (left if l else '.', at(0),
                                         right if rr else '.')

    if sel == 9:                    # interval (mixed fences)
        left = {0: '(', 1: ')', 2: '[', 3: ']'}.get(var & 0x3, '.')
        right = {0: '(', 1: ')', 2: '[', 3: ']'}.get((var >> 4) & 0x3, '.')
        return r'\left%s %s \right%s' % (left, at(0), right)

    if sel == 10:                   # root
        return (r'\sqrt{%s}' % at(0) if var == 0
                else r'\sqrt[%s]{%s}' % (at(1), at(0)))

    if sel == 11:                   # fraction
        if var & 0x2:               # slash fraction
            return r'%s/%s' % (at(0), at(1))
        return r'\frac{%s}{%s}' % (at(0), at(1))

    if sel in (12, 13):             # under/overbar
        bar = r'\underline' if sel == 12 else r'\overline'
        body = at(0)
        if var & 0x1:
            body = r'%s{%s}' % (bar, body)
        return r'%s{%s}' % (bar, body)

    if sel == 14:                   # arrow
        body = at(0)
        if var & 0x8:               # bottom slot
            cmd = r'\underleftrightarrow' if (var & 0x30) == 0x30 else (
                r'\underleftarrow' if var & 0x10 else r'\underrightarrow')
        else:
            cmd = r'\overleftrightarrow' if (var & 0x30) == 0x30 else (
                r'\overleftarrow' if var & 0x10 else r'\overrightarrow')
        return r'%s{%s}' % (cmd, body)

    if sel == 15:                   # integral(s)
        n = var & 0x3
        op = {1: r'\int', 2: r'\iint', 3: r'\iiint'}.get(n, r'\int')
        return _render_bigop(op, at(0), at(1), at(2), var)

    if sel in (16, 17, 18, 19, 20, 21, 22):
        op = {16: r'\sum', 17: r'\prod', 18: r'\coprod', 19: r'\bigcup',
              20: r'\bigcap', 21: at(3) or r'\int',
              22: at(3) or r'\sum'}[sel]
        return _render_bigop(op, at(0), at(1), at(2), var)

    if sel == 23:                   # limits
        return r'\underset{%s}{\overset{%s}{\lim}}%s' % (at(1), at(2), at(0))

    if sel in (24, 25):             # horizontal brace / bracket
        main, small = at(0), at(1)
        if sel == 24:
            return (r'\overbrace{%s}^{%s}' % (main, small) if var & 0x1
                    else r'\underbrace{%s}_{%s}' % (main, small))
        return (r'\overbrace{%s}^{%s}' % (main, small) if var & 0x1
                else r'\underbrace{%s}_{%s}' % (main, small))

    if sel == 26:                   # long division
        return r'\frac{%s}{%s}' % (at(0), at(1))

    if sel in (27, 28, 29):         # scripts
        if sel == 27:
            return '_{%s}' % at(0) if at(0).strip() else ''
        if sel == 28:
            return '^{%s}' % at(0) if at(0).strip() else ''
        parts = ''
        if at(0).strip():
            parts += '_{%s}' % at(0)
        if at(1).strip():
            parts += '^{%s}' % at(1)
        return parts

    if sel == 30:                   # Dirac bra-ket
        left, right = at(0), at(1)
        if left and right:
            return r'\left\langle %s \middle| %s \right\rangle' % (left, right)
        if left:
            return r'\left\langle %s \right|' % left
        return r'\left| %s \right\rangle' % right

    if sel == 31:
        return r'\vec{%s}' % at(0)
    if sel == 32:
        return r'\tilde{%s}' % at(0)
    if sel == 33:
        return r'\hat{%s}' % at(0)
    if sel == 34:
        return r'\overparen{%s}' % at(0)
    if sel == 36:
        return r'\overline{%s}' % at(0)
    if sel == 37:
        return r'\boxed{%s}' % at(0)

    return r'\mathrm{[TMPL%d]}%s' % (sel, ''.join(vals))


def _render_bigop(op, main, upper, lower, var):
    limits = ''
    if lower.strip():
        limits += '_{%s}' % lower
    if upper.strip():
        limits += '^{%s}' % upper
    # TeX does not treat the big operator as consuming an argument, so the
    # summand/integrand needs no braces (and the source often leaves the main
    # slot empty, with the operand following as a sibling).
    return op + limits + main


def render_template(rec, fonts):
    if rec.data.get('v5'):
        return render_template_v5(rec, fonts)
    sel = rec.data['selector']
    var = rec.data['variation']
    slots = _slot_lines(rec)
    vals = [_render_slot(s, fonts) for s in slots]

    def at(i):
        return vals[i] if i < len(vals) else ''

    if sel in (TM_ANGLE, TM_PAREN, TM_BRACE, TM_BRACK, TM_BAR, TM_DBAR,
               TM_FLOOR, TM_CEILING, TM_LBLB, TM_RBRB, TM_RBLB, TM_LBRP,
               TM_LPRB):
        fences = {
            TM_ANGLE: (r'\langle', r'\rangle'),
            TM_PAREN: ('(', ')'),
            TM_BRACE: (r'\{', r'\}'),
            TM_BRACK: ('[', ']'),
            TM_BAR: ('|', '|'),
            TM_DBAR: (r'\|', r'\|'),
            TM_FLOOR: (r'\lfloor', r'\rfloor'),
            TM_CEILING: (r'\lceil', r'\rceil'),
            TM_LBLB: (r'\{', r'\}'),
            TM_RBRB: (r'\}', r'\}'),
            TM_RBLB: (r'\}', r'\{'),
            TM_LBRP: (r'\{', ')'),
            TM_LPRB: ('(', r'\}'),
        }[sel]
        left, right = fences
        if var == 1:                # left only
            right = '.'
        elif var == 2:              # right only
            left = '.'
        return r'\left%s %s \right%s' % (left, at(0), right)

    if sel == TM_ROOT:
        if var == 0:
            return r'\sqrt{%s}' % at(0)
        return r'\sqrt[%s]{%s}' % (at(1), at(0))

    if sel == TM_FRACT:
        return r'\frac{%s}{%s}' % (at(0), at(1))

    if sel == TM_SCRIPT:
        # Right scripts: the base is whatever precedes the template in the
        # enclosing line, so slots are only [subscript, superscript].
        sub, sup = at(0), at(1)
        if var == 0:
            return '^{%s}' % sup if sup.strip() else ''
        if var == 1:
            return '_{%s}' % sub if sub.strip() else ''
        parts = ''
        if sub.strip():
            parts += '_{%s}' % sub
        if sup.strip():
            parts += '^{%s}' % sup
        return parts

    if sel == TM_LSCRIPT:
        # Leading scripts: same slot order; the base follows after the
        # template inside the enclosing line.
        sub, sup = at(0), at(1)
        parts = ''
        if var == 0 and sup.strip():
            parts = '^{%s}' % sup
        elif var == 1 and sub.strip():
            parts = '_{%s}' % sub
        elif var == 2:
            if sub.strip():
                parts += '_{%s}' % sub
            if sup.strip():
                parts += '^{%s}' % sup
        return parts

    if sel in (TM_UBAR, TM_OBAR):
        body = at(0)
        # MathType sometimes stores a separator (comma) inside a bar slot,
        # but the rendered bar does not cover it.
        prefix = ''
        while body[:1] in (',', ';', ':'):
            prefix += body[0]
            body = body[1:]
        suffix = ''
        while body[-1:] in (',', ';', ':'):
            suffix = body[-1] + suffix
            body = body[:-1]
        bar = r'\underline' if sel == TM_UBAR else r'\overline'
        return prefix + bar + '{%s}' % body + suffix

    if sel in (TM_LARROW, TM_RARROW, TM_BARROW):
        arrow = {TM_LARROW: r'\overleftarrow', TM_RARROW: r'\overrightarrow',
                 TM_BARROW: r'\overleftrightarrow'}[sel]
        return r'%s{%s}' % (arrow, at(0))

    if sel in (TM_SINT, TM_DINT, TM_TINT, TM_SSINT, TM_DSINT, TM_TSINT,
               TM_SUM, TM_ISUM, TM_PROD, TM_IPROD, TM_COPROD, TM_ICOPROD,
               TM_UNION, TM_IUNION, TM_INTER, TM_IINTER, TM_INTOP, TM_SUMOP):
        op = {
            TM_SINT: r'\int', TM_DINT: r'\iint', TM_TINT: r'\iiint',
            TM_SSINT: r'\int', TM_DSINT: r'\iint', TM_TSINT: r'\iiint',
            TM_SUM: r'\sum', TM_ISUM: r'\sum', TM_PROD: r'\prod',
            TM_IPROD: r'\prod', TM_COPROD: r'\coprod', TM_ICOPROD: r'\coprod',
            TM_UNION: r'\bigcup', TM_IUNION: r'\bigcup',
            TM_INTER: r'\bigcap', TM_IINTER: r'\bigcap',
            TM_INTOP: r'\int', TM_SUMOP: r'\sum',
        }[sel]
        # Actual v3 stream order is main, lower, upper, operator character
        # (the spec lists upper before lower; the bytes disagree).  The main
        # slot is often empty and the summand follows as a sibling.
        main, lower, upper = at(0), at(1), at(2)
        return _render_bigop(op, main, upper, lower, var)

    if sel == TM_LIM:
        main, lower, upper = at(0), at(1), at(2)
        if var == 0:
            return r'\underset{%s}{\lim}{%s}' % (upper, main)
        if var == 1:
            return r'\underset{%s}{\lim}{%s}' % (lower, main)
        return r'\underset{%s}{\overset{%s}{\lim}}{%s}' % (lower, upper, main)

    if sel == TM_LDIV:
        return r'\frac{%s}{%s}' % (at(0), at(1))

    if sel == TM_SLFRACT:
        return r'%s/%s' % (at(0), at(1))

    if sel == TM_UHBRACE:
        return r'\overbrace{%s}^{%s}' % (at(0), at(1))
    if sel == TM_LHBRACE:
        return r'\underbrace{%s}_{%s}' % (at(0), at(1))

    if sel == TM_UARROW:
        return r'\underrightarrow{%s}' % at(0)
    if sel == TM_OARROW:
        return r'\overrightarrow{%s}' % at(0)
    if sel == TM_OARC:
        return r'\overparen{%s}' % at(0)

    if sel == TM_DIRAC:
        return r'\left\langle %s \right\rangle' % at(0)

    # unknown template: emit slots joined, flagged
    return r'\mathrm{[TMPL%d]}%s' % (sel, ''.join(vals))


def _render_objects(objs, fonts):
    return render_line(Rec('line', objects=objs), fonts)


def _split_columns(line_rec):
    """Split a pile row at runs of >=2 spaces (legacy matrix alignment).

    Equation Editor 3.x often encodes matrices as a PILE whose rows align
    cells with runs of spaces rather than as MATRIX records.
    """
    groups = []
    cur = []
    run = 0
    for o in line_rec.data.get('objects', []):
        is_space = (o.kind == 'char' and not o.data.get('embell')
                    and o.data['char'] in SPACE_CODES)
        if is_space:
            run += 1
            if run >= 2:
                if cur:
                    groups.append(cur)
                    cur = []
            else:
                cur.append(o)
        else:
            run = 0
            cur.append(o)
    if cur:
        groups.append(cur)

    def _has_content(g):
        return any(not (o.kind == 'char' and not o.data.get('embell')
                        and o.data['char'] in SPACE_CODES) for o in g)

    return [g for g in groups if _has_content(g)]


def _pile_as_matrix(line_recs, fonts):
    cols = [_split_columns(l) for l in line_recs]
    counts = {len(g) for g in cols if g}
    if len(counts) != 1:
        return None
    n = counts.pop()
    if n < 2:
        return None
    rows = []
    for groups in cols:
        rows.append('&'.join(_render_objects(g, fonts) for g in groups))
    return r'\begin{array}{%s}%s\end{array}' % ('c' * n, r'\\'.join(rows))


def render_pile(rec, fonts):
    line_recs = [o for o in rec.data.get('rows', []) if o.kind == 'line']
    if not line_recs:
        return ''
    if len(line_recs) >= 2:
        mat = _pile_as_matrix(line_recs, fonts)
        if mat is not None:
            return mat
    rows = [render(o, fonts) for o in line_recs]
    rows = [r for r in rows if r.strip()]
    if not rows:
        return ''
    if len(rows) == 1:
        return rows[0]
    return r'\begin{array}{c}%s\end{array}' % r'\\'.join(rows)


def render_matrix(rec, fonts):
    rows = rec.data['rows_n']
    cols = rec.data['cols_n']
    cell_recs = [o for o in rec.data.get('cells', [])
                 if o.kind in ('line', 'pile', 'matrix')]

    # Some matrices are stored transposed: 1 x N with each cell a PILE that
    # holds the N values of one column.
    if cell_recs and all(o.kind == 'pile' for o in cell_recs):
        counts = {len([x for x in o.data.get('rows', []) if x.kind == 'line'])
                  for o in cell_recs}
        if len(counts) == 1:
            m = counts.pop()
            n = len(cell_recs)
            out = []
            for i in range(m):
                vals = []
                for p in cell_recs:
                    lines = [x for x in p.data.get('rows', []) if x.kind == 'line']
                    vals.append(render(lines[i], fonts))
                out.append('&'.join(vals))
            return r'\begin{array}{%s}%s\end{array}' % (
                'c' * n, r'\\'.join(out))

    cells = [render(o, fonts) for o in cell_recs]
    if not any(c.strip() for c in cells):
        return ''
    body = []
    for i in range(rows):
        body.append('&'.join(cells[i * cols:(i + 1) * cols]))
    return r'\begin{matrix}' + r'\\'.join(body) + r'\end{matrix}'


def render(rec, fonts=None):
    if fonts is None:
        fonts = {}
    k = rec.kind
    if k == 'line':
        return render_line(rec, fonts)
    if k == 'char':
        return render_char(rec, fonts)
    if k == 'tmpl':
        if 'font' in rec.data:
            fonts[rec.data['font'][0]] = rec.data['font'][1]
        return render_template(rec, fonts)
    if k == 'pile':
        return render_pile(rec, fonts)
    if k == 'matrix':
        return render_matrix(rec, fonts)
    if k == 'font':
        fonts[rec.data['tface']] = (rec.data['name'], rec.data['style'])
        return ''
    if k in ('size', 'typesize', 'ruler', 'embell', 'end', 'future'):
        return ''
    return ''


def tree_dump(recs, depth=0, out=None):
    out = out or []
    pad = '  ' * depth
    for rec in recs:
        if rec.kind == 'line':
            out.append('%sLINE opts=%d' % (pad, rec.opts))
            tree_dump(rec.data.get('objects', []), depth + 1, out)
        elif rec.kind == 'char':
            out.append('%sCHAR tf=%d ch=0x%04X %r emb=%s' % (
                pad, rec.data['typeface'], rec.data['char'],
                chr(rec.data['char']) if 32 <= rec.data['char'] < 127 else '',
                [e.data.get('embell') for e in rec.data.get('embell', [])]))
        elif rec.kind == 'tmpl':
            out.append('%sTMPL sel=%d var=%d opt=%d slots=%d' % (
                pad, rec.data['selector'], rec.data['variation'],
                rec.data['toptions'], len(rec.data.get('slots', []))))
            tree_dump(rec.data.get('slots', []), depth + 1, out)
        elif rec.kind == 'pile':
            out.append('%sPILE h=%d v=%d' % (pad, rec.data['halign'], rec.data['valign']))
            tree_dump(rec.data.get('rows', []), depth + 1, out)
        elif rec.kind == 'matrix':
            out.append('%sMATRIX %dx%d' % (pad, rec.data['rows_n'], rec.data['cols_n']))
            tree_dump(rec.data.get('cells', []), depth + 1, out)
        elif rec.kind == 'font':
            out.append('%sFONT tf=%d style=%d name=%r' % (
                pad, rec.data['tface'], rec.data['style'], rec.data['name']))
        elif rec.kind == 'size':
            out.append('%sSIZE %r' % (pad, rec.data))
        elif rec.kind == 'typesize':
            out.append('%sTYPESIZE %d' % (pad, rec.data['size']))
        elif rec.kind == 'embell':
            out.append('%sEMBELL %d' % (pad, rec.data.get('embell')))
        else:
            out.append('%s%s %r' % (pad, rec.kind.upper(), rec.data))
    return out


# ---------------------------------------------------------------- CLI

def main(argv):
    path = argv[1]
    tree = '--tree' in argv
    with open(path, 'rb') as f:
        data = f.read()
    try:
        import olefile
        import io
        if data[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
            ole = olefile.OleFileIO(io.BytesIO(data))
            data = ole.openstream('Equation Native').read()
    except ImportError:
        pass
    recs, version = parse_mtef(data)
    if tree:
        print('\n'.join(tree_dump(recs)))
    print(render_sequence(recs))


_KNOWN_CMDS = set('''
alpha beta gamma delta epsilon varepsilon zeta eta theta vartheta iota kappa
lambda mu nu xi omicron pi varpi rho varrho sigma varsigma tau upsilon phi
varphi chi psi omega Alpha Beta Gamma Delta Epsilon Zeta Eta Theta Iota Kappa
Lambda Mu Nu Xi Omicron Pi Rho Sigma Tau Upsilon Phi Chi Psi Omega
frac sqrt left right middle overline underline hat widehat bar tilde widetilde
vec dot ddot dddot begin end matrix array cases aligned pmatrix bmatrix vmatrix
Vmatrix smallmatrix mathrm mathit mathbf mathsf mathtt mathcal mathbb mathfrak
boldsymbol text operatorname operatorname sum prod coprod int iint iiint oint
bigcup bigcap bigoplus bigotimes bigodot bigvee bigwedge lfloor rfloor lceil
rceil langle rangle ldots cdots vdots ddots quad qquad pm mp times div cdot
bullet circ ast star dagger ddagger amalg infty partial nabla le leq ge geq ne
neq approx sim simeq cong equiv propto in notin ni subset supset subseteq
supseteq cup cap setminus emptyset varnothing forall exists nexists neg land
lor lnot Rightarrow Leftarrow leftrightarrow Leftrightarrow rightarrow
leftarrow longrightarrow longleftarrow mapsto uparrow downarrow prime bmod mod
lim log ln lg exp sin cos tan cot sec csc arcsin arccos arctan sinh cosh tanh
min max sup inf det dim ker deg arg hom gcd lcm phantom hphantom vphantom
boxed underbrace overbrace overrightarrow overleftarrow stackrel binom dbinom
tbinom genfrac color textcolor middle lt gt backslash lbrace rbrace lbrack
rbrack vert Vert lvert rvert lVert rVert dashv vdash models perp parallel
'''.split())
_KNOWN_PREFIXES = sorted(_KNOWN_CMDS, key=len, reverse=True)


def fix_ctrl_spacing(s):
    """Insert a space when a control word runs into a following variable.

    Equation Editor stores no separator between a symbol CHAR and the next
    text CHAR, so ``\\cdot`` followed by ``T`` becomes the single token
    ``\\cdotT``.  TeX sees an undefined macro and prints it literally.  Split
    only tokens that are not known macros, at the longest known prefix.
    """
    out = []
    i = 0
    n = len(s)
    while i < n:
        if s[i] == '\\':
            if i + 1 < n and s[i + 1] == '\\':
                out.append('\\\\')
                i += 2
                continue
            j = i + 1
            while j < n and s[j].isascii() and s[j].isalpha():
                j += 1
            if j > i + 1:
                w = s[i + 1:j]
                if w in _KNOWN_CMDS:
                    out.append('\\' + w)
                else:
                    for k in _KNOWN_PREFIXES:
                        if len(k) >= 2 and len(k) < len(w) and w.startswith(k):
                            out.append('\\' + k + ' ')
                            out.append(w[len(k):])
                            break
                    else:
                        out.append('\\' + w)
                i = j
            else:
                out.append(s[i:i + 2])
                i += 2
        else:
            out.append(s[i])
            i += 1
    return ''.join(out)


def _merge_scripts_once(s):
    """Merge `X_{a}_{b}` / `X^{a}^{b}` into `X_{ab}` / `X^{ab}`.

    Equation Editor can store a visually single subscript as several
    consecutive SUB records (e.g. P_{CMAX,c} is encoded as subscript
    "CMAX" followed by subscript ",c").  Rendering them separately yields
    invalid double subscripts that MathJax draws as a black bar.
    """
    out = []
    i = 0
    n = len(s)
    changed = False

    def group_end(pos):
        # pos points just after "{".
        depth = 1
        j = pos
        while j < n and depth:
            if s[j] == '{':
                depth += 1
            elif s[j] == '}':
                depth -= 1
            j += 1
        return j if depth == 0 else None

    while i < n:
        c = s[i]
        if c in '_^' and i + 1 < n and s[i + 1] == '{':
            end = group_end(i + 2)
            if end is not None and end + 1 < n and s[end] == c and s[end + 1] == '{':
                end2 = group_end(end + 2)
                if end2 is not None:
                    out.append(c + '{' + s[i + 2:end - 1] + s[end + 2:end2 - 1] + '}')
                    i = end2
                    changed = True
                    continue
        out.append(c)
        i += 1
    return ''.join(out), changed


def merge_adjacent_scripts(s):
    while True:
        s, changed = _merge_scripts_once(s)
        if not changed:
            return s


def render_sequence(recs):
    fonts = {}
    out = []
    for rec in recs:
        if rec.kind == 'font':
            fonts[rec.data['tface']] = (rec.data['name'], rec.data['style'])
        else:
            out.append(render(rec, fonts))
    s = ''.join(out)
    # Equation Editor often stores an ellipsis as literal dots.
    s = re.sub(r'\.{2,}', r'\\ldots ', s)
    # Equations authored with a CJK IME can carry full-width punctuation
    # (e.g. U+FF0C FULLWIDTH COMMA) inside the object; normalise it to ASCII
    # so the LaTeX is valid and renders as a math comma.
    s = s.translate({0xFF0C: ',', 0xFF08: '(', 0xFF09: ')',
                     0xFF0B: '+', 0xFF0D: '-', 0xFF1D: '=',
                     0xFF1A: ':', 0xFF1B: ';'})
    # A prime is itself a superscript in TeX; a script that directly follows
    # it (N'_{RB}^{UL}) is a second superscript and is invalid ("Double
    # exponent").  An empty group separates them visually identically.
    s = re.sub(r"'([_^])\{", r"'{}\1{", s)
    s = merge_adjacent_scripts(s)
    return fix_ctrl_spacing(s)


if __name__ == '__main__':
    main(sys.argv)
