---
name: 3gpp-convert
description: 3GPP 规范文档转换与验收流水线。用于把 .doc/.docx 规范（36.xxx/38.xxx 等）确定性转换为 Markdown，并完成结构校验、公式清点、视觉对照与验收报告。当用户要求转换/校验/拆分 3GPP 规范时使用。
---

# 3GPP 文档转换与验收流水线

## 核心原则（硬性规则，不得违反）

1. **转换和校验只能由脚本完成。** 任何 agent 都不得"读懂并重写"文档正文——那会退化为概率输出。Agent 只做判断类工作（剖析、仲裁、转写、视觉核对）。
2. **工序之间有门禁。** 门禁不通过禁止进入下一道工序，绝不"带病继续"。
3. **所有修正必须沉淀为规则或映射表。** 禁止直接编辑产出的 `.md`；否则不可复现。修的是 `docx2md.py` 或 `equations.csv`。
4. **未覆盖内容必须标记。** 文本框、嵌套表、无映射公式等，写成 `unsupported`，不得声称已转换。
5. **视觉核对是检测器，不是裁判。** `match` 不免检，`mismatch/uncertain` 必须转人工条目。

## 工具位置

```
TOOLS = scripts                 # 本 skill 自带脚本目录；下文 %TOOLS% 即指此处
  docx2md.py               # docx → markdown（原生 DOCX，表格/公式最保真；唯一转换后端）
  validate.py              # 结构校验（对源 docx 逐项比对）
  lint_md.py               # Markdown 可渲染性检查（块级公式进单元格、公式粘连、$ 不配对）
  md_preview.py            # 整份 md → 独立 HTML 预览（公式转内联 SVG，离线）
  g5_sampling.py           # 生成 G5 抽样清单 sampling.md + 可视化 sampling.html
  merge_eq.py              # 合并公式转写结果，生成 equations.csv
  eq_inventory.py          # 提取源 docx 的 OLE 公式、渲染预览、写 inventory.csv
  mtef2latex.py            # MTEF（Equation Editor 3.x / MathType）→ LaTeX，确定性解析
  mtef_propose.py          # 工序 3：为未映射公式生成 MTEF 提案 + 已映射公式对照检查
  mtef_compare.py          # MTEF 解析结果 vs equations.csv 的回归对照报告
  visual_pairs.py          # 生成公式/图片视觉对照图对 + pairs.json
  omml_pairs.py            # OMML 公式：源 PDF 裁剪 vs LaTeX 渲染（locate.json/items.json）
  compose_omml.py          # OMML 公式：合成对照图（供视觉核对员）
  batch_prepare.py         # 批量/语料模式：转换全部文档 + 全局去重 + 拼版 + assignments
  dedupe_omml.py           # 批量模式：OMML 按 (文档, LaTeX) 去重，保留代表项
  dup_verdicts.py          # 批量模式：重复项继承代表项 verdict（finalize 前运行）
  splice_omml_items.py     # 批量模式：某文档的 OMML 对照后补产出时，补进 assignments
  batch_finalize.py        # 批量/语料模式：合并 verdict → equations.csv + 重转 + 验收
  render_src.py            # 并行渲染 docx 内所有图片（OLE/pict/drawing）→ PNG
  compose_sheets.py        # 批量拼版（公式/图片公式/插图）
  scan_picture_formulas.py # 扫描 md 实际引用的图片，筛出图片公式候选并拼版
  split_docx.ps1           # 按页拆分 docx（PowerShell + WPS COM）
  doc2docx.ps1             # .doc → .docx（WPS COM）+ 页数
  doc2pdf.ps1              # docx → PDF（优先 Word，回退 WPS；OMML 必须用 Word）
  eqrender\render_latex.js # LaTeX → PNG（MathJax + resvg，离线）
  eqrender\render_batch.js # LaTeX 批量 → PNG（供 omml_pairs/compose_omml）
  eqrender\tex2svg.js      # LaTeX → 内联 SVG（MathJax，离线；供 md_preview/g5_sampling）
  equations.csv            # 公式映射表（md5,latex）
```

若迁移工具目录，只需改本节与 `reference/pipeline.md` 中的 `TOOLS` 路径。

## 转换

工序 1 使用 `docx2md.py`（原生 DOCX 解析，唯一转换后端）：

```bash
python -I %TOOLS%\docx2md.py <input.docx> <out.md> --eq-map %TOOLS%\equations.csv
```

表格网格与源 XML 精确一致，公式走 `equations.csv` 映射。后续工序（2–4.5）均基于此产物。

## 公式提案（MTEF）

OLE 公式的 `Equation Native` 流就是公式的结构化定义（Equation Editor 3.x 的 MTEF v3；MathType 4+ 的 v5），**不需要 OCR**。工序 3 先生成确定性提案：

```bash
python -I %TOOLS%\mtef_propose.py "%WORK%\<STEM>.docx" --eq-map %TOOLS%\equations.csv --outdir "%WORK%\eq_work"
```

产出：

- `eq_work\mtef_proposals.csv`：未命中映射的 `md5,latex` 提案，可直接交给 `merge_eq.py`；
- `eq_work\mtef_check.csv`：已映射公式的 `exact / equiv / mismatch` 对照。

规则：

- 提案必须由**另一个 agent** 对照 `eq_inventory.py` 渲染的原图复核后才能并入 `equations.csv`；不得自审、不得直接改 `.md`。
- `mismatch` 不一定是解析错误：现有 AI 映射也可能抄错（大小写、上下标位置、`I/l`、`/` 与 `\frac`）。以源图为准。
- **OLE 与显示图冲突以显示图为准**：`equations.csv` 保留显示值；冲突登记 `mtef_conflicts.csv`，
  `mtef_compare.py` / `mtef_propose.py` 加 `--conflicts` 后标为 `override`，不再算未处理 mismatch。
- 仅纯图片公式（无 MTEF）或解析失败时才回退到看图转写。OMML（`m:oMath`）由 `docx2md.py` 确定性转换，不走 MTEF；其视觉核对见工序 4.5。
- **OMML 必须用 Word 导出的 PDF 做视觉核对**：WPS COM 导出 PDF 时会把部分行内 OMML 渲染成空白，对照无意义。用 `doc2pdf.ps1`（默认优先 Word，回退 WPS）；回退到 WPS 时，OMML 条目应标 `uncertain` 转人工，不得判 `match`。
- 回归对照：

```bash
python -I %TOOLS%\mtef_compare.py "%WORK%\<STEM>.docx" --eq-map %TOOLS%\equations.csv --out "%WORK%\mtef_report.csv"
```

> 本 skill 只使用 docx2md（原生 DOCX 解析）；不采用 PDF/图像识别型转换器：它会拆分表格、公式为概率输出（命令粘连、丢下标等），保真度不足。

## 目录约定（每份文档）

- `DIR` = 源 doc 所在目录；`STEM` = 源文件名（不含扩展名）；`WORK` = `DIR\<STEM>_work`

```
DIR\
  <STEM>.doc                      # 源文件
  <STEM>_docx2md.md               # ✅ 最终 Markdown
  <STEM>_docx2md_media\           # ✅ 最终图片
  <STEM>_work\                    # 🗂 全部中间产物
    <STEM>.docx                   #   .doc→.docx 中间件
    manifest.json
    validation.json
    lint.json
    findings.json
    acceptance.md
    sampling.md / sampling.html   #   G5 清单 + 可视化对照页
    preview.html                  #   整份文档的可视化预览（可选）
    profile.json / verdicts.json
    eq_work\                      #   inventory.csv / previews / proposals / render / compare
    pairs\                        #   视觉对照图 + pairs.json
```

规则：
- **最终产物**只有 `<STEM>_docx2md.md` 与 `<STEM>_docx2md_media\`，直接放 `DIR`，交付/入库用这两个。
- **一切中间产物**（`.docx`、manifest、validation、findings、acceptance、eq_work、pairs、profile、verdicts 等）放 `WORK`；交付时整目录丢弃即可。
- 所有脚本的 `--json`、`outdir`、`pairs_dir`、`eq_work` 等参数一律指向 `%WORK%`；`docx2md` 的 `out.md` 指向 `%DIR%\<STEM>_docx2md.md`。
- 多分册共用同一 `DIR` 时，靠 `<STEM>_work` 天然隔离。

## 工序总览

| # | 工序 | 执行者 | 关键产出 | 门禁 |
|---|---|---|---|---|
| 0 | 入库 | 脚本 | `manifest.json` | 页数/表数/公式数已记录 |
| 1 | 转换 | 脚本 | `.md` + `_media/` | 正常退出 |
| 2 | 结构校验 | 脚本 | `validation.json` | 表数/行列/面积/文本 diff 全过 |
| 2.5 | 可渲染性检查 | 脚本 | `lint.json` | 无块级公式进单元格、无公式粘连、无 `$` 不配对 |
| 3 | 公式清点 | 脚本 + agent | `equations.csv` | 无未确认公式 |
| 3.5 | 图片公式扫描 | 脚本 + agent | `candidates.csv` + 拼版 + 映射 | 每个候选有 formula/figure 处置 |
| 4 | 差异仲裁 | agent | `findings.json` | 每条差异有归因与处置 |
| 4.5 | 视觉对照 | agent | `verdicts.json` | 无未处理 mismatch/uncertain |
| 5 | 抽样验收 | 人 | `sampling.md` + `sampling.html` + 签字报告 | 抽样全过 |
| 6 | 发布 | 脚本 | RAG chunk + 验收报告 | 报告完整 |
| 7 | 回归 | 脚本 | 回归报告 | 无新增差异 |

## 执行范围（默认全量）

调用本 skill 时**默认为全量**：工序 0–4.5 全部执行。其中工序 3 对**未命中 `equations.csv` 的公式先用 MTEF 解析器生成 LaTeX 提案，再由独立复核确认**，循环并入映射表、重跑转换，直到 `unmapped` 为空或每条都有明确处置（人工确认映射 / 标记为图片保留）。工序 5 抽样验收仍需人工签字。

- 公式提案由 `mtef_propose.py` 直接从 OLE 的 `Equation Native` 二进制（MTEF v3/v5）确定性生成；agent **不再从零看图转写**，只对提案做对照复核。无 MTEF（纯图片）或解析失败时才回退到看图转写。
- 默认全量，无需用户在指令里特别说明；agent 不得自行降级为"只转换+校验"。
- 若要缩减范围，用户须在指令中**明确**说，例如"只转换+结构校验"或"公式暂留图片、标未完成"；否则一律按全量执行。
- 公式量大时仍按工序 3 分批（5–10 张/批）复核，并由**另一个 agent 独立复核**，不得自审、不得跳过复核。
- 门禁照常：G3 未清零（仍有未处置公式）不得进入工序 6 发布，文档标记"未完成"。

详细步骤见 `reference/pipeline.md`；验收标准见 `reference/validation.md`。

## Subagent 角色

| 角色 | 时机 | 输入（小而精） | 输出 |
|---|---|---|---|
| 文档剖析员 | 新文档家族首次处理 | 结构统计摘要 | `profile.json` |
| 公式转写员 | 工序 3 | 未映射公式图（5–10 张/批） | `eq_proposals.csv` |
| 差异仲裁员 | 工序 4 | `validation.json` 的 failures | `findings.json` |
| 视觉核对员 | 工序 4.5 | `pairs.json` + 对照图 | `verdicts.json` |

提示词模板见 `reference/agents.md`；数据契约见 `reference/schemas.md`。

调用时使用 `general-purpose` 类型（需能读取本地图片）。每个 agent 的 prompt 必须包含：
- 只允许读取的文件路径；
- 明确、可穷举的任务条目；
- 严格的输出 JSON schema；
- 约束：不修改源文件、不臆测、不确定时标 `uncertain`。

## 快速开始

```powershell
# 约定：DIR=源目录, STEM=文件名, WORK=%DIR%\%STEM%_work
# 0) .doc → .docx（WPS COM）→ WORK
powershell -ExecutionPolicy Bypass -File %TOOLS%\doc2docx.ps1 -Path "%DIR%\%STEM%.doc" -OutPath "%WORK%\%STEM%.docx"

# 1) 转换：最终 md/media 写到 DIR
python -I %TOOLS%\docx2md.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" --eq-map %TOOLS%\equations.csv

# 1.5) 导出 PDF（视觉核对用；Word 优先，WPS 会丢行内 OMML）
powershell -ExecutionPolicy Bypass -File %TOOLS%\doc2pdf.ps1 -Path "%WORK%\%STEM%.docx" -OutPath "%WORK%\source.pdf"

# 2) 结构校验 → WORK
python -I %TOOLS%\validate.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" --json "%WORK%\validation.json"

# 2.5) 可渲染性检查 → WORK（exit 1 即 fail，先修转换器再继续）
python -I %TOOLS%\lint_md.py "%DIR%\%STEM%_docx2md.md" --json "%WORK%\lint.json"

# 3) 公式清点 → WORK\eq_work
python -I %TOOLS%\eq_inventory.py "%WORK%\%STEM%.docx" "%WORK%\eq_work"

# 4.5a) OMML 公式对照（文档含 m:oMath 时）→ WORK\eq_work\omml_pairs
python -I %TOOLS%\omml_pairs.py "%WORK%" "%WORK%\%STEM%.docx" "%WORK%\source.pdf"
node %TOOLS%\eqrender\render_batch.js "%WORK%\eq_work\omml_pairs\items.json" "%WORK%\eq_work\omml_pairs\render"
python -I %TOOLS%\compose_omml.py "%WORK%"
#      然后由视觉核对员读取 manifest.csv 与 Oxxx.png

# 4.5b) 公式/插图视觉对照 → WORK\pairs
python -I %TOOLS%\visual_pairs.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" "%TOOLS%\equations.csv" "%WORK%\pairs" --pdf "%WORK%\source.pdf"
#      然后由视觉核对员读取 %WORK%\pairs\pairs.json 与其中图片

# 5) G5 抽样清单：sampling.md + 可视化 sampling.html → WORK（人工核对签字）
python -I %TOOLS%\g5_sampling.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" "%WORK%\source.pdf" "%WORK%"

# 可选：整份文档的可视化预览（公式转 SVG、表格渲染，离线）→ WORK\preview.html
python -I %TOOLS%\md_preview.py "%DIR%\%STEM%_docx2md.md" "%WORK%\preview.html"
```

## 批量 / 语料模式

一次要处理一个规范族（例如 R14 的 17 个规范、几十个文档）时，不要为每个文档单独开会话。
批量模式把执行单位提升为**根目录**：转换/校验/合并仍由脚本完成，复核由 agent 按
`assignments` 批量完成，主会话只持有 verdict 摘要。

```powershell
$ROOT = "D:\ShaneChen\3GPP\R14"   # 其下是各规范子目录

# 1) 准备：.doc→.docx、转换、校验、清点、全局去重、渲染、拼版、分配（不调用 agent）
python -I %TOOLS%\batch_prepare.py "$ROOT" --workers 4

# 1.5) OMML 去重：同一文档内 LaTeX 相同的条目只复核一条，其余标 duplicate
python -I %TOOLS%\dedupe_omml.py "$ROOT"

# 2) 复核：一个会话里按 %ROOT%\corpus\assignments\*.json 起子 agent
#    verdict 写到 %ROOT%\corpus\reviews\*.json

# 2.5) 重复项继承代表项 verdict（复核完成后、finalize 之前跑）
python -I %TOOLS%\dup_verdicts.py "$ROOT"

# 3) 收尾：合并 verdict → equations.csv，重转全部文档，写验收
python -I %TOOLS%\batch_finalize.py "$ROOT"

# 4) 图片公式扫描：找出被误判为 figure 的大尺寸图片公式
python -I %TOOLS%\scan_picture_formulas.py "$ROOT"
#    按 corpus\picture_scan\assignments 起 agent 分类/转写，复核后并入 equations.csv，再重转
```

> 大尺寸公式图片会被 `batch_prepare.build_queue` 的尺寸启发式判成 `figure`，只做“图是否完整”的核对，**不会转写**。每轮批量必须跑 3.5 扫描，否则这批公式会一直是图片。

- 队列按 **MTEF 流哈希**和**图片 md5** 全局去重，同一公式跨规范只复核一次。
- **OMML 按 (文档, LaTeX) 去重**：3GPP 里同一公式在几十个 clause 反复出现，重复项不重复送审；`dedupe_omml.py` 保留代表项、其余记入 `corpus/omml_dupes.json`，`dup_verdicts.py` 让重复项继承代表项 verdict（evidence 写明代表项 id，可审计）。验收报告须注明该规则。
- 定位 OMML 公式时 `omml_pairs.py` 用 `token→页码` 倒排索引，只在可能含该公式的页里搜索，语义不变、大文档快数倍；不要在 900 页文档里逐条全页扫描。
- `mtef` 拼 10 条/张；`image`（无 MTEF 的图片公式）4 条/张、需要看图转写；`figure` 6 张/图。
- `batch_prepare.py` 不调用 agent；`batch_finalize.py` 会备份 `equations.csv`、冲突不覆盖、追加 audit。
- 详细数据契约见 `reference/batch.md`；批量复核 prompt 见 `reference/agents.md`。
- cover 只转换、不复核；文本框/内嵌文档仍是 `unsupported`，需在验收报告列出。

## 失败处理

| 情况 | 动作 |
|---|---|
| 表数/网格面积不符 | 停，修转换器，跑回归 |
| 文本出现白名单外差异 | 停，交差异仲裁员归因 |
| 公式未映射 | 进待办，不阻塞文本/表格，但文档标记"未完成" |
| 视觉 mismatch/uncertain | 转人工条目，不得自动放行 |
| 含文本框/嵌套表 | 标记 `unsupported`，报告中写明 |

## 禁止事项

- 禁止用 agent 生成的文本替换脚本输出。
- 禁止为了"对齐"而在公式里添加源文档没有的符号（如 `\times`）。
- 禁止在未跑回归的情况下修改 `docx2md.py`。
- 禁止把 `match` 当作验收通过的唯一依据。
