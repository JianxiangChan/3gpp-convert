# 3GPP-spec → Markdown conversion pipeline

A deterministic pipeline for converting 3GPP specifications (`.doc` / `.docx`, e.g. 36.xxx / 38.xxx) into Markdown, with structural validation, equation handling (MTEF/OLE → LaTeX), visual cross-checking and an acceptance report.

It is packaged as a **Claude Code skill** (`SKILL.md` + `reference/` + `templates/`) and ships the standalone scripts it drives (`scripts/`). The scripts are usable on their own without Claude.

> **Equation mapping tables** (`scripts/equations.csv`) are included in this repository. They are transcriptions derived from the 3GPP specifications — verify that redistribution complies with the applicable 3GPP terms before publishing. No 3GPP documents themselves are included.

## Why not PDF/OCR converters?

This pipeline parses the **original DOCX XML**, so tables keep exact `gridSpan`/`vMerge` geometry. Equations are decoded directly from the original OLE `Equation Native` binary by `scripts/mtef2latex.py` (MTEF v3/v5); reviewed results are frozen in an md5 → LaTeX table for fully deterministic conversion. PDF/render-based converters were evaluated and rejected: they split/merge tables and produce probabilistic formula LaTeX (glued commands like `\lfloorN`, dropped subscripts, empty `\begin{matrix}…\end{matrix}`).

## Requirements

- **Windows** for the full workflow:
  - `.doc → .docx` and page counting use **WPS Office COM** (`KWps.Application`) via `doc2docx.ps1` / `split_docx.ps1`.
  - PDF export for visual verification uses `doc2pdf.ps1`: **Microsoft Word first**, WPS as fallback. This matters: WPS COM's PDF export drops some inline OMML formulas (blank gaps), while Word renders them.
  - WMF/EMF equation images are rasterised with Windows `System.Drawing` (PowerShell).
  - Already-`.docx` input still needs PowerShell for WMF rendering.
- **Python 3.8+** — `Pillow` and `olefile` are the third-party dependencies (`visual_pairs.py`; `mtef2latex.py` reads the OLE streams). Everything else uses the standard library.
- `PyMuPDF` (`pymupdf`) is optional: needed for source-page crops in `visual_pairs.py --pdf`, `omml_pairs.py` and `g5_sampling.py`.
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
  doc2pdf.ps1            # docx -> PDF (Word first, WPS fallback)
  docx2md.py             # DOCX -> Markdown (tables as HTML, OLE/OMML equations via eq-map)
  validate.py            # structural validation against the source DOCX
  lint_md.py             # Markdown renderability lint (block math in cells, glued math)
  md_preview.py          # full document -> standalone HTML (math as inline SVG)
  g5_sampling.py         # G5 checklist: sampling.md + rendered sampling.html
  eq_inventory.py        # extract OLE equations, render previews, inventory.csv
  merge_eq.py            # merge LaTeX proposals into equations.csv (CSV-quoted)
  visual_pairs.py        # build source/output image pairs for visual review
  omml_pairs.py          # locate OMML formulas in the PDF, build SRC/OUT pairs
  compose_omml.py        # compose OMML comparison images
  batch_prepare.py       # batch mode: convert a corpus, dedupe, render sheets, assignments
  batch_finalize.py      # batch mode: merge verdicts, re-convert, write acceptance
  render_src.py          # parallel render of all docx images to PNG
  compose_sheets.py      # compose batch review sheets (mtef/image/figure)
  eqrender/              # LaTeX -> PNG/SVG (MathJax + resvg)
```

## Quick start

```bat
:: DIR  = folder containing the source doc;  STEM = source filename
:: WORK = %DIR%\%STEM%_work   (all intermediates)

:: 0) .doc -> .docx  -> WORK
powershell -ExecutionPolicy Bypass -File scripts\doc2docx.ps1 -Path "%DIR%\%STEM%.doc" -OutPath "%WORK%\%STEM%.docx"

:: 1) convert  -> final md/media written next to the source doc
python -I scripts\docx2md.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" --eq-map scripts\equations.csv

:: 1.5) export PDF for visual verification (Word first; WPS drops inline OMML)
powershell -ExecutionPolicy Bypass -File scripts\doc2pdf.ps1 -Path "%WORK%\%STEM%.docx" -OutPath "%WORK%\source.pdf"

:: 2) validate against the source DOCX  -> WORK
python -I scripts\validate.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" --json "%WORK%\validation.json"

:: 2.5) markdown renderability lint  -> WORK (exit 1 = gate failure)
python -I scripts\lint_md.py "%DIR%\%STEM%_docx2md.md" --json "%WORK%\lint.json"

:: 4.5a) OMML formulas (if the document contains m:oMath) -> WORK\eq_work\omml_pairs
python -I scripts\omml_pairs.py "%WORK%" "%WORK%\%STEM%.docx" "%WORK%\source.pdf"
node scripts\eqrender\render_batch.js "%WORK%\eq_work\omml_pairs\items.json" "%WORK%\eq_work\omml_pairs\render"
python -I scripts\compose_omml.py "%WORK%"

:: G5) human-review checklist + rendered HTML  -> WORK
python -I scripts\g5_sampling.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" "%WORK%\source.pdf" "%WORK%"

:: optional: whole-document HTML preview (math as SVG, offline)
python -I scripts\md_preview.py "%DIR%\%STEM%_docx2md.md" "%WORK%\preview.html"
```

### Batch / corpus mode

When a whole spec family (e.g. R14, 17 specs, dozens of documents) is converted,
use batch mode instead of opening one session per document.  Conversion,
validation and merging stay scripted; review is decoupled and done in one
session from `corpus/assignments/*.json`.

```bat
:: ROOT = directory whose subdirectories are the spec folders
:: 1) prepare: .doc->.docx, convert, validate, dedupe, render, compose sheets
python -I scripts\batch_prepare.py "%ROOT%" --workers 4

:: 2) review: agents read corpus\assignments\*.json and write corpus\reviews\*.json

:: 3) finalize: merge verdicts -> equations.csv, re-convert, write acceptance
python -I scripts\batch_finalize.py "%ROOT%"
```

- Review queue is deduped by MTEF stream hash and image md5 across documents.
- `mtef` sheets hold 10 formulas; `image` (pure-image formulas) 4 per sheet and
  require transcription; `figure` sheets hold 6 figures.
- `batch_finalize.py` backs up `equations.csv`, never overwrites conflicts, and
  appends to `equations.audit.csv`.
- Full contract: `reference/batch.md`.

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
python -I scripts\merge_eq.py eq_work\inventory.csv scripts\equations.csv proposals\*.csv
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

本仓库把 3GPP 规范（DOCX 原生 XML）确定性转成 Markdown：表格按 `gridSpan`/`vMerge` 精确还原；公式优先用 `mtef2latex.py` 直接解析 OLE 的 `Equation Native`（MTEF v3/v5）生成 LaTeX（`mtef_propose.py` 产出提案、人工/agent 复核后并入 `equations.csv`），再经映射表确定性输出；并提供结构校验、公式清点、视觉复核与验收报告。仅支持 Windows（WPS COM + PowerShell 渲染 WMF）。仓库不含任何规范文档本身；公式映射表 `scripts/equations.csv` 随仓库提供（由规范派生，发布/再分发前请确认符合 3GPP 条款）。用法见上。
