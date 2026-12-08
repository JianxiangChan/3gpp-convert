# 工序详细说明

`TOOLS = scripts`（skill 根目录下的 `scripts/`，下文 `%TOOLS%` 即指此处）

## 目录约定（每份文档）

`DIR` = 源 doc 目录，`STEM` = 源文件名，`WORK = DIR\<STEM>_work`：

- **最终产物**：`DIR\<STEM>_docx2md.md` + `DIR\<STEM>_docx2md_media\`
- **中间产物**：全部在 `WORK\`（`<STEM>.docx`、manifest/validation/lint/findings/acceptance、`eq_work\`、`pairs\`、`sampling.md`/`sampling.html`、`preview.html`、profile/verdicts 等）
- 脚本参数：`--json` / `outdir` / `pairs_dir` / `eq_work` 指向 `%WORK%`；`docx2md` 的 `out.md` 指向 `%DIR%\<STEM>_docx2md.md`。

---

## 工序 0：入库

**目标**：得到一个可用、可追溯的 docx。

1. 解压原始 zip（`36521-1-g90.zip` → `36521-1-g90_s00-s05.docx` 等）。
2. `.doc` 转 `.docx`（WPS COM）：

```powershell
$app = New-Object -ComObject KWps.Application
$app.Visible = $false; $app.DisplayAlerts = 0
$doc = $app.Documents.Open($path, $false, $false)
$doc.SaveAs2($docxPath, 12)     # 12 = wdFormatXMLDocument
$doc.Close($false); $app.Quit()
```

3. 记录统计并写入 `%WORK%\manifest.json`：

```powershell
$doc.Repaginate()
$doc.ComputeStatistics(2)        # 页数
```

同时用 Python 统计 `<w:tbl>` 数、OLE 对象数、`embeddings/*.bin` 数、`word/media/*` 数。

**门禁 G0**：页数 > 0；`manifest.json` 生成。

---

## 工序 1：转换

使用 `docx2md.py`（原生 DOCX 解析，唯一转换后端）：

```bash
python -I %TOOLS%\docx2md.py "%WORK%\<STEM>.docx" "%DIR%\<STEM>_docx2md.md" --eq-map %TOOLS%\equations.csv
```

产出：
- `%DIR%\<STEM>_docx2md.md`（最终 Markdown）
- `%DIR%\<STEM>_docx2md_media/`（最终图片，WMF/EMF 已转 PNG，按内容去重）
- 控制台统计：`tables/images/equations/chars`

**门禁 G1**：进程正常退出，md 非空。

> 本 skill 只使用 docx2md；不采用 PDF/图像识别型转换器（表格会被拆分/合并，公式为概率输出且有命令粘连、丢下标等硬伤）。

---

## 工序 2：结构校验

`validate.py` 逐项对照源 docx：

1. 表格数量；
2. 每张表的行数、网格面积 `sum(colspan × rowspan)`；
3. 单元格文本（去空白后）与 XML 文本 diff；
4. 图片引用是否全部可解析到本地文件；
5. 公式对象数 = 映射命中数 + 待确认数。

产出 `validation.json`。**门禁 G2**：全部 `pass`，或差异仅落在已知转换白名单内。

---

## 工序 2.5：Markdown 可渲染性检查

**目标**：结构校验只保证“内容对”，不保证“渲染得出来”。本工序用确定性规则检查最终 `.md` 的版式缺陷，不依赖浏览器/渲染器。

```bash
python -I %TOOLS%\lint_md.py "%DIR%\<STEM>_docx2md.md" --json "%WORK%\lint.json"
```

检查项（任一命中即 exit 1）：
- `block_math_in_table`：表格单元格内出现 `$$…$$`。多数渲染器在 HTML 块内不解析公式，多行还会破坏单元格；
- `inline_math_glued`：行内公式与紧随的字母/数字粘连（`$N_{oc}$at antenna port`）；
- `unbalanced_inline_math`：一行内未转义 `$` 为奇数，定界符不配对。

**门禁 G2.5**：`findings` 为空。命中时**修转换器**（不得手工改 `.md`），然后重跑工序 1–2.5。

---

## 工序 3：公式清点

**默认全量执行**：对 `unmapped` 必须走「转写 → 独立复核 → 并入映射表 → 重跑」循环直到清零（或每条有处置），除非用户在指令中明确要求跳过公式转写。

1. 脚本提取所有 OLE 对象（`w:object`），按 md5 去重；
2. 渲染预览图（`wmf_to_png`）；
3. 与 `equations.csv` 比对，输出：
   - `mapped`：命中映射；
   - `unmapped`：待处理。

对 `unmapped`：
- 先跑 **MTEF 提案**（确定性，直接从 `Equation Native` 二进制解析）：

  ```bash
  python -I %TOOLS%\mtef_propose.py "%WORK%\<STEM>.docx" --eq-map %TOOLS%\equations.csv --outdir "%WORK%\eq_work"
  ```

  产出 `mtef_proposals.csv`（md5,latex）与 `mtef_check.csv`（已映射公式的对照）。

- 提案交**公式转写员/复核员**（5–10 张/批）对照原图逐条确认；确认的是“提案是否正确”，
  不再从零看图抄写。只有无 MTEF（纯图片）或解析失败时才回退到看图转写：
- 确认结果写入 `eq_proposals.csv`（md5,latex）；
- 再由**独立复核**（另一个 agent 或人）抽检；
- 通过后并入 `equations.csv`，重新跑工序 1–2。

**门禁 G3**：`unmapped` 为空，或每条都有明确处置（人工确认映射 / 标记为图片保留）。

---

## 工序 3.5：图片公式扫描（无 OLE / 无 MTEF）

有些公式是以普通 WMF/EMF 图片粘贴的（`w:drawing` / `w:pict`），没有 Equation OLE，也没有 OMML。批量分类器会把尺寸大的图片判成 `figure`，只核对“图是否完整”，**不会转写**；`validate.py` 也只统计 OLE，抓不到它们。附录里的 8×8/16×16 相关矩阵、36.133 的 75 条公式都是这种情况。

每轮批量在发布前必须跑：

```bash
python -I %TOOLS%\scan_picture_formulas.py "%ROOT%"
```

1. 只扫描 **md 实际引用的 media 图片**（不是 queue 全量），按源图 md5 全局去重；
2. 用颜色/墨迹比例筛候选（黑白、稀疏文字），输出 `corpus\picture_scan\candidates.csv` 与 6 张/版的拼版；
3. 由**图片分类员**判 `formula / table / figure / blank`，只有 `formula` 进入转写；
4. 转写 → LaTeX 渲染 vs 源图**独立视觉复核** → 写入 `equations.csv` → 重跑工序 1–2。

**门禁 G3.5**：每个候选都有处置（transcribed / figure / table / blank），新增映射都有独立复核记录。

---

## 工序 4：差异仲裁

**差异仲裁员**只读 `validation.json` 的差异数组，不读整份文档。每条给出：

```json
{"id":"F-001","kind":"converter_bug|unsupported|source_anomaly|known_transform",
 "location":"...","evidence":"...","action":"..."}
```

处置规则：
- `converter_bug` → 改 `docx2md.py`，跑回归（工序 7）；
- `known_transform` → 加入白名单（`validation.md`）；
- `unsupported` / `source_anomaly` → 记录进验收报告。

**门禁 G4**：没有未归因的差异。

---

## 工序 4.5：视觉对照（抽样）

先导出 PDF（Word 优先；见工序 5 的说明）：

```bash
powershell -ExecutionPolicy Bypass -File %TOOLS%\doc2pdf.ps1 -Path "%WORK%\<STEM>.docx" -OutPath "%WORK%\source.pdf"
```

### 4.5a OMML（`m:oMath`）

OMML 不是图片，`visual_pairs.py` 不覆盖。用 `omml_pairs.py` 在源 PDF 中定位每个公式并裁剪：

```bash
python -I %TOOLS%\omml_pairs.py "%WORK%" "%WORK%\<STEM>.docx" "%WORK%\source.pdf"
node %TOOLS%\eqrender\render_batch.js "%WORK%\eq_work\omml_pairs\items.json" "%WORK%\eq_work\omml_pairs\render"
python -I %TOOLS%\compose_omml.py "%WORK%"
```

产出 `eq_work\omml_pairs\`：`locate.json`、`items.json`、`render\`、`O###.png`（SRC 在上、OUT 在下）、`manifest.csv`。
**必须用 Word 导出的 PDF**：WPS COM 的 `ExportAsFixedFormat` 会把部分行内 OMML 渲染成空白，对照无意义；
若只能拿到 WPS PDF，OMML 条目一律标 `uncertain`，不得判 `match`。
定位采用“最近标题页 + 该节内段落文本最长匹配 + 按文档顺序回填页号”，比只按段落首句搜索稳定。

### 4.5b 公式/插图

```bash
python -I %TOOLS%\visual_pairs.py <docx> <out.md> <eq.csv> <pairs_dir> --pdf <input.pdf>
```

产出 `pairs_dir\pairs.json`：

```json
[{"id":"E1","type":"equation","md5":"...","pair":"...\\eq00_pair.png"},
 {"id":"F1","type":"figure","caption":"Figure 5.4.2-1","pair":"...\\fig00_pair.png"}]
```

**视觉核对员**按 `agents.md` 的清单逐张判定，写 `verdicts.json`。

抽样策略：
- 公式：全量（唯一数量通常很小）；
- 图片：全量；
- 表格：10% 抽样，优先合并表头。

**门禁 G4.5**：没有未处理的 `mismatch` / `uncertain`；二者一律转人工条目。

---

## 工序 5：抽样验收（人）

生成人工核对清单与可视化对照页：

```bash
python -I %TOOLS%\g5_sampling.py "%WORK%\<STEM>.docx" "%DIR%\<STEM>_docx2md.md" "%WORK%\source.pdf" "%WORK%"
```

产出：

- `%WORK%\sampling.md`：随机 20 个表格单元格（源/输出并排）+ 随机 5 个条款（附 PDF 页码范围）；
- `%WORK%\sampling.html`：自包含对照页——A 部分文本并排；B 部分左侧为源 PDF 该条款范围截图、右侧为**渲染后的 md**（标题/表格/公式已还原）。

`source.pdf` 由 `doc2pdf.ps1` 导出：优先 Microsoft Word（`Word.Application`），回退 WPS（`KWps.Application`）。**OMML 视觉核对必须用 Word 导出的 PDF**——WPS 会把部分行内 OMML 渲染成空白；回退到 WPS 时，OMML 条目应标 `uncertain` 转人工。缺失 PDF 时脚本仍生成清单，但 B 部分无截图。

另可生成整份文档的阅读预览（不是门禁）：

```bash
python -I %TOOLS%\md_preview.py "%DIR%\<STEM>_docx2md.md" "%WORK%\preview.html"
```

- 公式 `$...$` / `$$...$$` → MathJax 内联 SVG（离线，无 CDN）；
- 原始 HTML 表格、列表、图片（内嵌 data URI）直接渲染。

由人核对 `sampling.html` 并在验收报告签字。**门禁 G5**：抽样全过。

> 说明：`sampling.html` / `preview.html` 只是阅读与核对载体，**不是最终产物**；最终入库仍是 `%DIR%\<STEM>_docx2md.md` + `_media\`。

---

## 工序 6：发布

- 按条款号切 chunk，metadata：`spec / release / version / page`；
- 用 `templates/acceptance-report.md` 生成验收报告；
- 报告与 `validation.json`、`verdicts.json` 一起归档。

---

## 工序 7：回归

每次修改 `docx2md.py` 或 `equations.csv`：

1. 重跑历史文档的工序 1–2；
2. 与上次 `validation.json` 对比；
3. 任何新增差异必须解释并修复。

**门禁 G7**：无新增差异。

---

## 拆分文档（按页）

```powershell
powershell -ExecutionPolicy Bypass -File %TOOLS%\split_docx.ps1 -Path <docx> -PagesPerChunk 50
```

注意：
- 拆分会在分块边界切断表格（`-KeepTables` 可避免，但页数会不均）；
- 拆分后的分块页眉可能丢失样式（渲染出"错误！文档中没有指定样式的文字。"），需要在 PDF 导出前修复或忽略该区域。
