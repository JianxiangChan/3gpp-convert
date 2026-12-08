#!/usr/bin/env python3
"""Deterministic Markdown rendering-hazard lint for converted specs.

Structural validation (validate.py) compares against the source DOCX and is
blind to how the generated Markdown will *render*: it normalises away
whitespace, strips tags, and whitelists OLE->LaTeX.  This linter catches the
presentation defects that only appear when the md is rendered:

  * block math ($$...$$) inside an HTML table cell  -> raw "$$" in most
    renderers, and a multi-line cell that breaks the table
  * inline math glued to the following word/number ("$N_{oc}$at ...")
  * unbalanced inline-math delimiters on a line

It is renderer-independent (no headless browser/pandoc needed) and returns
exit code 1 if any error is found.

Usage:
  python lint_md.py out.md [--json lint.json]
Exit: 0 clean, 1 errors, 2 usage error.
"""
import sys, re, json, argparse

RULES = {
    'block_math_in_table': '块级公式 $$...$$ 出现在表格单元格内：多数渲染器不解析，且多行会破坏单元格',
    'inline_math_glued': '行内公式与其后的字母/数字粘连（源文档中由公式图右侧留白形成）',
    'unbalanced_inline_math': '一行内未转义的 $ 数量为奇数（行内公式定界符不配对）',
}

CODE = re.compile(r'`[^`\n]*`')


def mask_code(s):
    """Blank out inline code spans, preserving offsets/lengths."""
    return CODE.sub(lambda m: ' ' * len(m.group(0)), s)


def line_of(s, off):
    return s.count('\n', 0, off) + 1


def scan(md):
    findings = []
    masked = mask_code(md)

    # 1) block math inside tables
    for ti, m in enumerate(re.finditer(r'<table>.*?</table>', masked, re.S), 1):
        block = m.group(0)
        for mm in re.finditer(r'\$\$', block):
            off = m.start() + mm.start()
            findings.append({
                'rule': 'block_math_in_table',
                'line': line_of(md, off),
                'table': ti,
                'snippet': md[off:off + 40].replace('\n', '\\n'),
            })

    # strip tables before the line-oriented checks
    body = masked
    for m in re.finditer(r'<table>.*?</table>', masked, re.S):
        body = body[:m.start()] + ' ' * (m.end() - m.start()) + body[m.end():]

    # 2) inline math glued to alphanumerics.  Pair the unescaped '$'
    #    delimiters left-to-right (1st-2nd, 3rd-4th, ...): treating every '$'
    #    as a potential opener mis-pairs a *closing* '$' with the next formula
    #    and reports false positives when emphasis markers (* / **) sit
    #    between two formulas.
    for ln_no, line in enumerate(body.split('\n'), 1):
        dollars = [m.start() for m in re.finditer(r'(?<!\\)\$', line)]
        for k in range(0, len(dollars) - 1, 2):
            close = dollars[k + 1]
            nxt = line[close + 1:close + 2]
            if nxt and nxt.isalnum():
                findings.append({
                    'rule': 'inline_math_glued',
                    'line': ln_no,
                    'snippet': line[dollars[k]:dollars[k] + 40],
                })

    # 3) unbalanced inline-math delimiters, per line, outside $$ blocks
    in_block = False
    for ln, line in enumerate(md.split('\n'), 1):
        if line.strip() == '$$' or line.lstrip().startswith('$$'):
            # toggle for lone-delimiter display math; "$$x$$" is balanced
            if line.strip() != '$$':
                continue
            in_block = not in_block
            continue
        if in_block or ln <= 0:
            continue
        stripped = CODE.sub('', line).replace('\\$', '')
        if stripped.count('$') % 2:
            findings.append({
                'rule': 'unbalanced_inline_math',
                'line': ln,
                'snippet': line.strip()[:60],
            })

    return findings


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('md')
    ap.add_argument('--json')
    a = ap.parse_args()
    md = open(a.md, encoding='utf-8').read()
    findings = scan(md)
    result = {'md': a.md, 'rules': RULES, 'findings': findings,
              'pass': not findings}
    text = json.dumps(result, ensure_ascii=False, indent=2)
    if a.json:
        open(a.json, 'w', encoding='utf-8').write(text)
    print(text)
    return 0 if not findings else 1


if __name__ == '__main__':
    sys.exit(main())
