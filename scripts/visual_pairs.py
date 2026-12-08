#!/usr/bin/env python3
"""Build visual comparison pairs: source (docx / exported PDF) vs converted Markdown.

Two kinds of pairs:
  * equations : source WMF/EMF render  vs  LaTeX render (MathJax)
  * figures   : PDF crop around the figure caption  vs  extracted image in the md

Usage:
  python visual_pairs.py input.docx converted.md eqmap.csv outdir [--pdf input.pdf]
"""
import sys, os, re, zipfile, hashlib, subprocess, csv, tempfile, json
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx2md import wmf_to_png

from PIL import Image, ImageDraw, ImageFont

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
V = '{urn:schemas-microsoft-com:vml}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'

HERE = os.path.dirname(os.path.abspath(__file__))
RENDER_JS = os.path.join(HERE, 'eqrender', 'render_latex.js')


def load_csv_map(path):
    m = {}
    with open(path, encoding='utf-8-sig', newline='') as f:
        for row in csv.reader(f):
            if len(row) >= 2 and row[0].strip() and not row[0].startswith('#'):
                m[row[0].strip().lower()] = row[1].strip()
    return m


def docx_images(path):
    z = zipfile.ZipFile(path)
    rels = {}
    for r in ET.fromstring(z.read('word/_rels/document.xml.rels')):
        rels[r.get('Id')] = r.get('Target') or ''
    body = ET.fromstring(z.read('word/document.xml')).find(W + 'body')
    out = []
    for p in body.iter(W + 'p'):
        for r in p.iter(W + 'r'):
            for x in r:
                rid = None
                kind = None
                if x.tag == W + 'object':
                    im = x.find('.//' + V + 'imagedata')
                    if im is not None:
                        rid, kind = im.get(R + 'id'), 'ole'
                elif x.tag == W + 'pict':
                    im = x.find('.//' + V + 'imagedata')
                    if im is not None:
                        rid, kind = im.get(R + 'id'), 'pict'
                elif x.tag == W + 'drawing':
                    b = x.find('.//' + A + 'blip')
                    if b is not None:
                        rid, kind = b.get(R + 'embed'), 'drawing'
                if rid and rid in rels:
                    tgt = rels[rid]
                    try:
                        data = z.read('word/' + tgt.lstrip('/'))
                    except KeyError:
                        continue
                    out.append({'kind': kind, 'target': tgt, 'data': data,
                                'md5': hashlib.md5(data).hexdigest()})
    return out


def render_to_png(data, ext, dst):
    if ext in ('.wmf', '.emf'):
        tmp = dst + ext
        with open(tmp, 'wb') as f:
            f.write(data)
        ok = wmf_to_png(tmp, dst)
        try:
            os.remove(tmp)
        except OSError:
            pass
        return ok
    with open(dst, 'wb') as f:
        f.write(data)
    return True


def render_latex(tex, dst):
    tmp = dst + '.tex'
    with open(tmp, 'w', encoding='utf-8') as f:
        f.write(tex)
    try:
        r = subprocess.run(['node', RENDER_JS, tmp, dst], capture_output=True, timeout=120)
        return r.returncode == 0 and os.path.exists(dst)
    except Exception:
        return False
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


def _font(sz):
    for p in ('C:/Windows/Fonts/segoeui.ttf', 'C:/Windows/Fonts/arial.ttf'):
        try:
            return ImageFont.truetype(p, sz)
        except Exception:
            pass
    return ImageFont.load_default()


def _load(p, w):
    im = Image.open(p).convert('RGBA')
    bg = Image.new('RGBA', im.size, (255, 255, 255, 255))
    bg.alpha_composite(im)
    im = bg.convert('RGB')
    h = int(im.height * w / im.width)
    return im.resize((max(w, 1), max(h, 1)), Image.LANCZOS)


def compose(items, dst, width=1500):
    """items: [(label, png_path), ...] stacked vertically."""
    f = _font(22)
    pad, lblh = 14, 32
    ims = [_load(p, width) for _, p in items]
    H = sum(i.height + lblh + pad for i in ims) + pad
    out = Image.new('RGB', (width + 2 * pad, H), (246, 246, 246))
    d = ImageDraw.Draw(out)
    y = pad
    for (label, _), im in zip(items, ims):
        d.text((pad, y), label, fill=(20, 20, 20), font=f)
        y += lblh
        out.paste(im, (pad, y))
        d.rectangle([pad - 1, y - 1, pad + im.width, y + im.height], outline=(180, 180, 180))
        y += im.height + pad
    out.save(dst)


def _norm(s):
    return re.sub(r'\s+', '', s or '')


def pdf_figure_crop(pdf, caption_prefix, dst):
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            return False
    doc = fitz.open(pdf)
    target = _norm(caption_prefix)
    mnum = re.match(r'Figure\s*([0-9A-Za-z.\-]+)', caption_prefix)
    num = _norm(mnum.group(1)).rstrip('.') if mnum else None
    for page in doc:
        blocks = [b for b in page.get_text('blocks') if b[6] == 0]
        hit = None
        for i, b in enumerate(blocks):
            # only real captions: "Figure X:" or "Figure X." — not body text
            # like "Figure 5.4.2-1 shows the relation ..."
            m = re.match(r'\s*Figure\s*([0-9A-Za-z.\-]+)\s*[:.]', b[4] or '')
            if m and (num is None or _norm(m.group(1)).rstrip('.') == num):
                hit = (i, b)
                break
        if not hit:
            continue
        i, b = hit
        prev_bottom = blocks[i - 1][3] if i > 0 else page.rect.y0 + 20
        top = prev_bottom + 2
        # figures often contain their own text labels, so "previous text block"
        # may sit inside the figure: fall back to a fixed band above the caption
        if b[1] - top < 60:
            top = max(page.rect.y0 + 20, b[1] - 0.45 * page.rect.height)
        clip = fitz.Rect(page.rect.x0 + 28, top, page.rect.x1 - 28, b[1] - 2)
        if clip.height < 20:
            continue
        pix = page.get_pixmap(clip=clip, dpi=150)
        pix.save(dst)
        return True
    return False


def main():
    args = [a for a in sys.argv[1:]]
    pdf = None
    no_eq = '--no-equations' in args
    if no_eq:
        args.remove('--no-equations')
    if '--pdf' in args:
        i = args.index('--pdf')
        pdf = args[i + 1]
        del args[i:i + 2]
    if len(args) != 4:
        print(__doc__)
        return 1
    docx, md_path, eq_csv, outdir = args
    os.makedirs(outdir, exist_ok=True)
    eqmap = load_csv_map(eq_csv)
    imgs = docx_images(docx)

    pairs = []
    # ---- equations: source render vs LaTeX render (one pair per unique image;
    # 3GPP repeats the same formula dozens of times and the converter emits it
    # once, so pairing every occurrence would produce thousands of duplicates)
    eq_no = 0
    seen_eq = set()
    for k, im in (() if no_eq else enumerate(imgs)):
        # every kind (ole / pict / drawing) that docx2md consults against the
        # equation map is an equation; restrict by map membership, not kind.
        if im['md5'] not in eqmap:
            continue
        if im['md5'] in seen_eq:
            continue
        seen_eq.add(im['md5'])
        src = os.path.join(outdir, 'eq%02d_source.png' % k)
        out = os.path.join(outdir, 'eq%02d_output.png' % k)
        dst = os.path.join(outdir, 'eq%02d_pair.png' % k)
        if not render_to_png(im['data'], os.path.splitext(im['target'])[1].lower(), src):
            continue
        if not render_latex(eqmap[im['md5']], out):
            continue
        compose([('SOURCE  (original %s)' % os.path.splitext(im['target'])[1],
                  src), ('OUTPUT  (LaTeX)', out)], dst)
        eq_no += 1
        pairs.append({'id': 'E%d' % eq_no, 'type': 'equation',
                      'md5': im['md5'], 'pair': dst})

    # ---- figures: PDF crop vs md image (dedupe by content md5; the converter
    # emits each unique image once, so md refs are in first-emission order)
    md = open(md_path, encoding='utf-8').read()
    emitted = []
    seen_fig = set()
    for im in imgs:
        # docx2md converts any image whose bytes are in the equation map to
        # LaTeX, for ole/pict/drawing alike; those must not be counted as
        # figures or the emitted/md order drifts (e.g. drawing formulas).
        if im['md5'] in eqmap:
            continue
        if im['md5'] in seen_fig:
            continue
        seen_fig.add(im['md5'])
        emitted.append(im)
    # dedupe refs by link (the converter emits one link per unique image but
    # repeats it at every occurrence, while `emitted` is deduped by md5)
    refs = list(dict.fromkeys(re.findall(r'!\[[^\]]*\]\(([^)]+)\)', md)))
    for idx, (im, ref) in enumerate(zip(emitted, refs)):
        src_png = os.path.join(outdir, 'fig%02d_source.png' % idx)
        ext = os.path.splitext(im['target'])[1].lower()
        if not render_to_png(im['data'], ext, src_png):
            continue
        md_img = os.path.join(os.path.dirname(os.path.abspath(md_path)),
                              ref.replace('/', os.sep))
        if not os.path.exists(md_img):
            continue
        # caption right after the image
        pos = md.find(ref)
        after = md[pos:pos + 400]
        cap = re.search(r'Figure\s+[0-9][0-9A-Za-z.\-]*', after)
        pair = os.path.join(outdir, 'fig%02d_pair.png' % idx)
        fig_no = sum(1 for p in pairs if p['type'].startswith('figure')) + 1
        if pdf and cap:
            crop = os.path.join(outdir, 'fig%02d_pdfcrop.png' % idx)
            if pdf_figure_crop(pdf, cap.group(0), crop):
                compose([('SOURCE  (PDF around "%s")' % cap.group(0), crop),
                         ('OUTPUT  (image in md)', md_img)], pair)
                pairs.append({'id': 'F%d' % fig_no, 'type': 'figure',
                              'caption': cap.group(0), 'md5': im['md5'], 'pair': pair})
                continue
        # fallback: compare source render with md image (validates extraction only)
        compose([('SOURCE  (%s)' % ext, src_png), ('OUTPUT  (image in md)', md_img)], pair)
        pairs.append({'id': 'F%d' % fig_no, 'type': 'figure-self',
                      'caption': cap.group(0) if cap else '', 'md5': im['md5'], 'pair': pair})

    manifest = os.path.join(outdir, 'pairs.json')
    with open(manifest, 'w', encoding='utf-8') as f:
        json.dump(pairs, f, ensure_ascii=False, indent=2)

    print('pairs:', len(pairs), '-> manifest:', manifest)
    for p in pairs:
        print(' ', p['id'], p['type'], p.get('caption', ''), '->', p['pair'])
    return 0


if __name__ == '__main__':
    sys.exit(main())
