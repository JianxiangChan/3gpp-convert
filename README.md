# 3GPP-spec → Markdown conversion pipeline

A deterministic pipeline for converting 3GPP specifications (`.doc` / `.docx`, e.g. 36.xxx / 38.xxx) into Markdown, with structural validation, equation (OLE → LaTeX) handling, visual cross-checking and an acceptance report.

It is packaged as a **Claude Code skill** (`SKILL.md` + `reference/` + `templates/`) and ships the standalone scripts it drives (`scripts/`). The scripts are usable on their own without Claude.

> **Equation mapping tables** (`scripts/eq_<spec>.csv`) are included in this repository. They are transcriptions derived from the 3GPP specifications — verify that redistribution complies with the applicable 3GPP terms before publishing. No 3GPP documents themselves are included.

## Why not PDF/OCR converters?

This pipeline parses the **original DOCX XML**, so tables keep exact `gridSpan`/`vMerge` geometry and equations are taken from their original OLE objects. PDF/render-based converters were evaluated and rejected: they split/merge tables and produce probabilistic formula LaTeX (glued commands like `\lfloorN`, dropped subscripts, empty `\begin{matrix}…\end{matrix}`).

## Requirements

- **Windows** for the full workflow:
  - `.doc → .docx` and page counting use **WPS Office COM** (`KWps.Application`) via `doc2docx.ps1` / `split_docx.ps1`.
  - WMF/EMF equation images are rasterised with Windows `System.Drawing` (PowerShell).
  - Already-`.docx` input still needs PowerShell for WMF rendering.
- **Python 3.8+** — `Pillow` is the only third-party dependency (`visual_pairs.py`). Everything else uses the standard library.
- **Node.js** (optional) for `scripts/eqrender/` (MathJax + resvg, LaTeX → PNG). Run `npm install` inside `scripts/eqrender/` first; `node_modules/` is git-ignored.
```bash
pip install -r requirements.txt
cd scripts/eqrender && npm install    # optional, for formula rendering
```

## Layout

```
SKILL.md                 # the Claude Code skill (procedure + gates)
reference/               # pipeline details, validation rules, schemas, agent prompts
templates/               # acceptance-report template
scripts/
  doc2docx.ps1           # .doc -> .docx (WPS COM) + page count
  split_docx.ps1         # split docx by page (WPS COM)
  docx2md.py             # DOCX -> Markdown (tables as HTML, OLE equations via eq-map)
  validate.py            # structural validation against the source DOCX
  eq_inventory.py        # extract OLE equations, render previews, inventory.csv
  merge_eq.py            # merge LaTeX proposals into eq_<spec>.csv (CSV-quoted)
  visual_pairs.py        # build source/output image pairs for visual review
  eqrender/              # LaTeX -> PNG (MathJax + resvg)
```

## Quick start

```bat
:: DIR  = folder containing the source doc;  STEM = source filename
:: WORK = %DIR%\%STEM%_work   (all intermediates)

:: 0) .doc -> .docx  -> WORK
powershell -ExecutionPolicy Bypass -File scripts\doc2docx.ps1 -Path "%DIR%\%STEM%.doc" -OutPath "%WORK%\%STEM%.docx"

:: 1) convert  -> final md/media written next to the source doc
python -I scripts\docx2md.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" --eq-map scripts\eq_<spec>.csv

:: 2) validate against the source DOCX  -> WORK
python -I scripts\validate.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" --json "%WORK%\validation.json"
```

### Output layout

Final deliverables stay **next to the source document**; every intermediate goes into a per-document work folder, so shipping is just the `.md` + `_media/`:

```
DIR\
  <STEM>.doc
  <STEM>_docx2md.md            # deliverable
  <STEM>_docx2md_media\        # deliverable images
  <STEM>_work\                 # intermediates: docx, manifest, validation, findings,
                               # acceptance, eq_work\, pairs\, profile/verdicts …
```

### Equations (OLE objects)

`docx2md.py` replaces each OLE equation with `$latex$` when the **MD5 of its rendered image bytes** is in the map file (`md5,latex` per line, CSV-quoted). Unmapped equations are emitted as images and reported by `validate.py`.

To build/extend a map:

```bat
python -I scripts\eq_inventory.py "%WORK%\%STEM%.docx" "%WORK%\eq_work"   :: md5 + previews + inventory.csv
:: transcribe the preview images to LaTeX (see reference/agents.md), then:
python -I scripts\merge_eq.py eq_work\inventory.csv scripts\eq_<spec>.csv proposals\*.csv
```

The map is keyed by image bytes, so it only reuses formulas rendered identically; each spec version usually needs its own additions.

## Verification model

Everything is asserted against the **source DOCX XML**, never against another converter's output:

- table count / per-table rows / grid area must be equal;
- normalised cell text must match (whitelist: `w:tab`, Symbol-font `U+F0xx`, HTML entities, `<br/>`, `<sub>/<sup>`, image/OLE representation changes, materialised Word auto-numbering);
- every image reference resolves to a local file;
- every OLE equation is either mapped or explicitly marked as an image (pending).

See `reference/validation.md` and `reference/pipeline.md`.

## Configuration

Paths are passed as arguments; only the docs refer to `%TOOLS%` (= `scripts/`). A sample `config.example` shows the optional `TOOLS` / `EQ_DIR` environment variables. No hostnames or credentials are hard-coded.

## License

MIT — see `LICENSE`. Third-party notes: WPS Office and Node packages (`mathjax-full`, `@resvg/resvg-js`) are used at runtime and are not bundled.

## 中文简介

本仓库把 3GPP 规范（DOCX 原生 XML）确定性转成 Markdown：表格按 `gridSpan`/`vMerge` 精确还原，公式从原始 OLE 对象经 `eq_<spec>.csv` 映射为 LaTeX；并提供结构校验、公式清点/转写、视觉复核与验收报告。仅支持 Windows（WPS COM + PowerShell 渲染 WMF）。仓库不含任何规范文档或其派生数据（公式表需自行生成）。用法见上。
