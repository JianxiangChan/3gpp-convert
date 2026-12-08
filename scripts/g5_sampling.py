#!/usr/bin/env python3
"""Generate the G5 human-sampling checklist for a converted spec.

Produces, in outdir:
  * sampling.md   - 20 random table cells (source vs output) + 5 random clauses
  * sampling.html - self-contained review page: source PDF page crops next to
                    the rendered md excerpt (formulas as inline SVG)

Usage:
  python g5_sampling.py input.docx converted.md source.pdf outdir [--seed N] [--eqrender DIR]

source.pdf is optional: pass '-' to skip page screenshots.
"""
import sys, os, re, random, html, argparse, json

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import validate as v
import md_preview as mp

W = v.W


def clean(s):
    s = re.sub(r'!\[[^\]]*\]\([^)]*\)', '', s)
    s = re.sub(r'<[^>]+>', '', s)
    s = html.unescape(s).replace('**', '').replace('&#42;', '*')
    return re.sub(r'\s+', ' ', s).strip()


def load_pdf(path):
    if not path or path == '-':
        return None
    try:
        import pymupdf
        return pymupdf.open(path)
    except Exception as e:
        print('WARN: cannot open PDF (%s); page screenshots skipped' % e, file=sys.stderr)
        return None


def pdf_find_page(pdf, pdf_toc, heading):
    m = re.match(r'([0-9A-Z][0-9A-Za-z._-]*)', heading)
    if not m:
        return None
    num = m.group(1)

    def norm(x):
        return re.sub(r'\s+', '', x)

    for lvl, title, page in pdf_toc:
        if norm(title).startswith(norm(num)):
            return page
    t = re.sub(r'^\s*[0-9A-Z][0-9A-Z._-]*\s+', '', heading)
    pat = re.compile(re.escape(num) + r'\s*' + re.escape(t[:30]), re.S)
    for i, p in enumerate(pdf):
        if pat.search(p.get_text()):
            return i + 1
    return None


def clause_pages(pdf, pg, num, nnum, max_pages=5):
    """Page crops from this clause heading to the next heading (stacked)."""
    def blocks_of(i):
        return [b for b in pdf[i].get_text('blocks') if b[6] == 0]

    start_i = pg - 1
    blocks = blocks_of(start_i)
    cur = None
    for b in blocks:
        if b[4].strip().replace('\n', ' ').startswith(num):
            cur = b
            break
    if cur is None:
        pix = pdf[start_i].get_pixmap(dpi=110)
        return [(pix.tobytes('png'), '第 %d 页（整页）' % pg)], 'PDF 第 %d 页' % pg

    end_i, end_b = None, None
    if nnum:
        for b in blocks:
            if b[1] > cur[3] and b[4].strip().replace('\n', ' ').startswith(nnum):
                end_i, end_b = start_i, b
                break
    if end_i is None and nnum:
        for i in range(start_i + 1, min(len(pdf), start_i + 12)):
            for b in blocks_of(i):
                if b[4].strip().replace('\n', ' ').startswith(nnum):
                    end_i, end_b = i, b
                    break
            if end_i is not None:
                break
    capped = False
    if end_i is None:
        end_i, end_b, capped = min(len(pdf) - 1, start_i + max_pages - 1), None, True
    if end_i - start_i + 1 > max_pages:
        end_i, end_b, capped = start_i + max_pages - 1, None, True

    out = []
    for i in range(start_i, end_i + 1):
        page = pdf[i]
        top = cur[1] - 8 if i == start_i else 28
        bot = (end_b[1] - 8) if (i == end_i and end_b is not None) else (page.rect.y1 - 42)
        clip = __import__('pymupdf').Rect(20, max(0, top), page.rect.x1 - 20, bot)
        if clip.height < 24:
            clip = __import__('pymupdf').Rect(20, 28, page.rect.x1 - 20, page.rect.y1 - 42)
        out.append((page.get_pixmap(clip=clip, dpi=140).tobytes('png'),
                    '第 %d 页' % (i + 1)))
    label = ('PDF ' + out[0][1] + '（条款区域）') if len(out) == 1 else \
            ('PDF 第 %d–%d 页（条款范围）' % (start_i + 1, end_i + 1))
    if capped:
        label += ' — 仅显示前 %d 页' % len(out)
    return out, label


def excerpt(lines, heads, idx, lvl):
    end = len(lines)
    for j in range(idx + 1, len(lines)):
        m = re.match(r'^(#{1,6}) ', lines[j])
        if m and len(m.group(1)) <= lvl:
            end = j
            break
    return '\n'.join(lines[idx:end]).strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('md')
    ap.add_argument('pdf')
    ap.add_argument('outdir')
    ap.add_argument('--seed', type=int, default=20261207)
    ap.add_argument('--eqrender')
    a = ap.parse_args()
    os.makedirs(a.outdir, exist_ok=True)

    st, src, z, ole, tb = v.read_docx(a.docx)
    mt, body, imgs = v.read_md(a.md, os.path.dirname(os.path.abspath(a.md)))

    random.seed(a.seed)
    cands = []
    for ti, (s_t, m_t) in enumerate(zip(st, mt)):
        for ri, (sr, mr) in enumerate(zip(s_t, m_t)):
            for ci, (sc, mc) in enumerate(zip(sr, mr)):
                s, o = clean(sc[0]), clean(mc[0])
                if s and o and s == o:
                    cands.append((ti + 1, ri + 1, ci + 1, s, o))
    pick = random.sample(cands, min(20, len(cands)))

    md = open(a.md, encoding='utf-8').read()
    lines = md.split('\n')
    heads = []
    for i, l in enumerate(lines):
        m = re.match(r'^(#{1,6}) (.+)$', l)
        if m:
            heads.append((i, len(m.group(1)), m.group(2)))
    hp = random.sample(heads, min(5, len(heads)))

    pdf = load_pdf(a.pdf)
    toc = pdf.get_toc() if pdf else []
    exs = [excerpt(lines, heads, i, l) for i, l, h in hp]
    texmap = mp.render_tex(mp.collect_tex('\n'.join(exs)), a.eqrender)

    # ---- sampling.md ----
    L = ['# G5 抽样清单（人工核对用）', '',
         '> 可视化对照版：`sampling.html`（源 PDF 页截图 + 渲染后的 md，双击即可看）。',
         '> A 部分左右两列都是文本；B 部分页码仅用于定位。', '',
         '源：`%s`；输出：`%s`' % (os.path.basename(a.docx), os.path.basename(a.md)), '',
         '## A. 20 个随机表格单元格', '',
         '| # | 表 | 行 | 单元格 | 源文本 | 输出文本 | 一致 | 核对人 |',
         '|---|---|---|---|---|---|---|---|']
    for i, (t, r, c, s, o) in enumerate(pick, 1):
        L.append('| %d | %d | %d | %d | %s | %s | ☐ | |'
                 % (i, t, r, c, s[:50].replace('|', '\\|'), o[:50].replace('|', '\\|')))
    L += ['', '## B. 5 个随机条款', '', '| # | 级别 | 标题 | PDF 页 | 结果 | 核对人 |',
          '|---|---|---|---|---|---|']
    clause_meta = []
    for i, (idx, lvl, h) in enumerate(hp, 1):
        m = re.match(r'([0-9A-Z][0-9A-Za-z._-]*)', h)
        num = m.group(1) if m else ''
        nnum = ''
        for (li, lv, title) in heads:
            if li > idx and lv <= lvl:
                mm = re.match(r'([0-9A-Z][0-9A-Za-z._-]*)', title)
                nnum = mm.group(1) if mm else ''
                break
        page = pdf_find_page(pdf, toc, h) if pdf else None
        crop = clause_pages(pdf, page, num, nnum) if (pdf and page) else ([], '')
        clause_meta.append((h, lvl, crop))
        L.append('| %d | H%d | %s | %s | ☐ | |' % (i, lvl, h.replace('|', '\\|'), crop[1] or '—'))
    open(os.path.join(a.outdir, 'sampling.md'), 'w', encoding='utf-8').write('\n'.join(L) + '\n')

    # ---- sampling.html ----
    H = ['<!doctype html><html><head><meta charset="utf-8"><title>G5 抽样核对</title><style>',
         mp.CSS,
         '.card{border:1px solid #ccc;border-radius:6px;margin:16px 0;padding:12px;display:grid;grid-template-columns:1fr 1fr;gap:16px}',
         '.card img.page{max-width:100%;border:1px solid #ddd;display:block;margin:4px 0 8px}',
         '.md{border:1px solid #e3e3e3;border-radius:4px;padding:10px 14px;max-height:680px;overflow:auto}',
         '.md table{width:auto;font-size:12px}.md td{border:1px solid #bbb;padding:3px 6px}',
         '.note{background:#fff8e6;border-left:4px solid #e0a800;padding:8px 12px;font-size:13px}',
         '</style></head><body><article>',
         '<h1>G5 人工抽样核对</h1>',
         '<p class="note">A 部分左右两列均为文本，直接比对勾选；B 部分左侧为源 PDF 页截图，右侧为渲染后的 md（标题/表格/公式已还原）。</p>',
         '<h2>A. 20 个随机表格单元格</h2><table>',
         '<tr><th>#</th><th>表/行/单元</th><th>源文本</th><th>输出文本</th><th>一致</th></tr>']
    for i, (t, r, c, s, o) in enumerate(pick, 1):
        H.append('<tr><td>%d</td><td>%d / %d / %d</td><td>%s</td><td>%s</td><td>☐</td></tr>'
                 % (i, t, r, c, html.escape(s[:120]), html.escape(o[:120])))
    H.append('</table><h2>B. 5 个随机条款</h2>')
    for i, ((idx, lvl, h), ex, cm) in enumerate(zip(hp, exs, clause_meta), 1):
        H.append('<div class="card"><div><b>%d. H%d %s</b><div style="color:#666;font-size:12px">%s</div>'
                 % (i, lvl, html.escape(h), html.escape(cm[2][1] or '')))
        for png, pl in cm[2][0]:
            H.append('<div style="font-size:11px;color:#888">%s</div>'
                     '<img class="page" src="data:image/png;base64,%s">'
                     % (pl, __import__('base64').b64encode(png).decode()))
        H.append('</div><div><div style="font-size:12px;color:#666">渲染后的 md</div>'
                 '<div class="md">%s</div></div></div>'
                 % mp.md_to_html(ex, os.path.dirname(os.path.abspath(a.md)), texmap))
    H.append('</article></body></html>')
    open(os.path.join(a.outdir, 'sampling.html'), 'w', encoding='utf-8').write('\n'.join(H))
    print('wrote %s/sampling.md and sampling.html' % a.outdir)
    return 0


if __name__ == '__main__':
    sys.exit(main())
