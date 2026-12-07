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
  merge_eq.py              # 合并公式转写结果，生成 eq_<spec>.csv
  eq_inventory.py          # 提取源 docx 的 OLE 公式、渲染预览、写 inventory.csv
  visual_pairs.py          # 生成公式/图片视觉对照图对 + pairs.json
  split_docx.ps1           # 按页拆分 docx（PowerShell + WPS COM）
  doc2docx.ps1             # .doc → .docx（WPS COM）+ 页数
  eqrender\render_latex.js # LaTeX → PNG（MathJax + resvg，离线）
  eq_<spec>.csv            # 公式映射表（md5,latex）
```

若迁移工具目录，只需改本节与 `reference/pipeline.md` 中的 `TOOLS` 路径。

## 转换

工序 1 使用 `docx2md.py`（原生 DOCX 解析，唯一转换后端）：

```bash
python -I %TOOLS%\docx2md.py <input.docx> <out.md> --eq-map %TOOLS%\eq_<spec>.csv
```

表格网格与源 XML 精确一致，公式走 `eq_<spec>.csv` 映射。后续工序（2–4.5）均基于此产物。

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
    findings.json
    acceptance.md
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
| 3 | 公式清点 | 脚本 + agent | `equations.csv` | 无未确认公式 |
| 4 | 差异仲裁 | agent | `findings.json` | 每条差异有归因与处置 |
| 4.5 | 视觉对照 | agent | `verdicts.json` | 无未处理 mismatch/uncertain |
| 5 | 抽样验收 | 人 | 签字报告 | 抽样全过 |
| 6 | 发布 | 脚本 | RAG chunk + 验收报告 | 报告完整 |
| 7 | 回归 | 脚本 | 回归报告 | 无新增差异 |

## 执行范围（默认全量）

调用本 skill 时**默认为全量**：工序 0–4.5 全部执行。其中工序 3 对**未命中 `eq_<spec>.csv` 的公式自动转写 LaTeX 并做独立复核**，循环并入映射表、重跑转换，直到 `unmapped` 为空或每条都有明确处置（人工确认映射 / 标记为图片保留）。工序 5 抽样验收仍需人工签字。

- 默认全量，无需用户在指令里特别说明；agent 不得自行降级为"只转换+校验"。
- 若要缩减范围，用户须在指令中**明确**说，例如"只转换+结构校验"或"公式暂留图片、标未完成"；否则一律按全量执行。
- 公式量大时仍按工序 3 分批（5–10 张/批）转写，并由**另一个 agent 独立复核**，不得自审、不得跳过复核。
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
python -I %TOOLS%\docx2md.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" --eq-map %TOOLS%\eq_<spec>.csv

# 2) 结构校验 → WORK
python -I %TOOLS%\validate.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" --json "%WORK%\validation.json"

# 3) 公式清点 → WORK\eq_work
python -I %TOOLS%\eq_inventory.py "%WORK%\%STEM%.docx" "%WORK%\eq_work"

# 4.5) 视觉对照 → WORK\pairs
python -I %TOOLS%\visual_pairs.py "%WORK%\%STEM%.docx" "%DIR%\%STEM%_docx2md.md" eq.csv "%WORK%\pairs" --pdf "%WORK%\source.pdf"
#      然后由视觉核对员读取 %WORK%\pairs\pairs.json 与其中图片
```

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
