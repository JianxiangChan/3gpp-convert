# 工序详细说明

`TOOLS = scripts`（skill 根目录下的 `scripts/`，下文 `%TOOLS%` 即指此处）

## 目录约定（每份文档）

`DIR` = 源 doc 目录，`STEM` = 源文件名，`WORK = DIR\<STEM>_work`：

- **最终产物**：`DIR\<STEM>_docx2md.md` + `DIR\<STEM>_docx2md_media\`
- **中间产物**：全部在 `WORK\`（`<STEM>.docx`、manifest/validation/findings/acceptance、`eq_work\`、`pairs\`、profile/verdicts 等）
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
python -I %TOOLS%\docx2md.py "%WORK%\<STEM>.docx" "%DIR%\<STEM>_docx2md.md" --eq-map %TOOLS%\eq_<spec>.csv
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

## 工序 3：公式清点

**默认全量执行**：对 `unmapped` 必须走「转写 → 独立复核 → 并入映射表 → 重跑」循环直到清零（或每条有处置），除非用户在指令中明确要求跳过公式转写。

1. 脚本提取所有 OLE 对象（`w:object`），按 md5 去重；
2. 渲染预览图（`wmf_to_png`）；
3. 与 `eq_<spec>.csv` 比对，输出：
   - `mapped`：命中映射；
   - `unmapped`：待处理。

对 `unmapped`：
- 交**公式转写员**（5–10 张/批）产出 `eq_proposals.csv`；
- 再由**独立复核**（另一个 agent 或人）逐条确认；
- 通过后并入 `eq_<spec>.csv`，重新跑工序 1–2。

**门禁 G3**：`unmapped` 为空，或每条都有明确处置（人工确认映射 / 标记为图片保留）。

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

脚本生成抽样清单（随机 20 个单元格 + 全部唯一公式 + 随机 5 页），附源 PDF 页码。由人核对并签字。**门禁 G5**：抽样全过。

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
