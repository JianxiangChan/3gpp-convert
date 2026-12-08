# 公式处理规范

## 公式的三种来源

| 来源 | 判定 | 处理方式 | 确定性 |
|---|---|---|---|
| **OLE + MTEF**（Equation 3.0 / MathType） | `w:object` + `Equation Native` 流 | **已实现**：`mtef2latex.py` 解析 MTEF v3/v5 → LaTeX | 高（结构解析） |
| **纯图片**（`w:pict` / `w:drawing`） | 无 MTEF | 渲染 PNG + `md5 → LaTeX` 映射表 | 一次性人工后确定 |
| **OMML**（`m:oMath`） | 公式即 XML | **已实现**：`docx2md.py` 确定性转换 OMML → LaTeX | 高（结构解析） |

3GPP 的 36 系列旧版本以 Equation 3.0 为主，但较新的版本 OMML 不少（例如 36.211 V16.8.0 的 s09–sxx 分册有 130 个）；不要假设"新版就没有 WMF"。

OMML 的视觉核对必须用 **Microsoft Word 导出的 PDF**（`doc2pdf.ps1`）：WPS 的 PDF 导出会把部分行内 OMML 渲染成空白。用 `omml_pairs.py` + `compose_omml.py` 生成 SRC/OUT 对照图。

注意：

- 同一公式在文档中可能既有 OLE 版本、又有直接粘贴的 `w:pict` 图片版本；**图片版本没有 MTEF**，
  只能走映射/人工转写（36.521 a20 中 s08 有 7 张、s09 约 19 张公式图片）。
- OLE 对象的 ProgID 不一定包含 `Equation`（见过被截断成 `Microsoft` 的 Equation 3.0 对象）。
  判断依据应是 OLE 流里是否存在 **`Equation Native`**，而不是只看 ProgID。
- Mathcad 等其它 OLE 公式对象没有 `Equation Native`，MTEF 无法解析。

## MTEF 提案流程（工序 3）

```bash
python -I %TOOLS%\mtef_propose.py <docx> --eq-map %TOOLS%\equations.csv --outdir <WORK>\eq_work
```

- `mtef_proposals.csv`：未命中映射的 `md5,latex`，可直接交 `merge_eq.py`；
- `mtef_check.csv`：已映射公式的 `exact / equiv / mismatch`；
- 提案由**另一个 agent** 对照原图复核后并入 `equations.csv`；不得自审；
- 解析器覆盖：LINE / CHAR / TMPL / PILE / MATRIX / EMBELL / RULER / SIZE / FONT，
  v3 的位打包 tag 与 v5 的独立 options 字节、v5 定义记录（FONT_DEF、EQN_PREFS 等）；
- 回归对照：`mtef_compare.py`（语义归一化后统计 exact/equiv/mismatch）。

> 注意：`mismatch` 可能是**现有映射抄错**，不一定是解析错误。36.521 语料中已确认的
> AI 误抄包括：`E_s` 写成 `E_S`、`I_or` 写成 `l_or`、`I_ot` 写成 `R_ot`、
> 上下标 `(j)` 位置、`N_ZC` 大小写、斜杠分式 `1/9` 写成 `\frac{1}{9}`。
> 遇到 mismatch 先看原图再下结论。

## OLE 与显示图冲突的裁决

当 OLE `Equation Native` 与缓存 WMF/文档显示图不一致时（数字、逗号/撇号、大小写等）：

1. **以文档显示图为准**。`equations.csv` 保留显示值，转换输出以映射表为最终真值。
2. 在 `mtef_conflicts.csv` 登记：`md5,decision,display_latex,mtef_latex,note`；
   `decision=display` 表示按显示图裁决，`manual` 表示显示图本身不可读、需人工确认。
3. `mtef_compare.py` / `mtef_propose.py` 加 `--conflicts <csv>` 后，`decision=display`
   的条目标为 `override`，不再算作未处理 mismatch。
4. 例：36.521-1 g90 的 NOTE 18（页码 2511）显示 `/0.5`，OLE 存 `/0.4`；
   按显示图取 `0.5`，OLE 的 `0.4` 作为源数据不一致记录，不用于转换。

## 映射表格式

`equations.csv`，两列：

```csv
md5,latex
9277a9cd7a8a98649a79b5854507977d,\mathrm{Nominal\ channel\ spacing}=...
```

- 第一列是**图片字节的 md5**（不是文件名）；
- 第二列是 LaTeX，**必须与源图完全一致**，不得添加源图没有的符号。

### 反例（曾经犯过）

源图：`⌊ … ⌋ 0.3 [MHz]`（并排，无乘号）
错误：`…\right\rfloor\times0.3…`（多加了 `\times`）
视觉对照会抓出此类差异。

## 转写流程

1. 脚本提取所有 OLE，去重，渲染预览图；
2. 未映射项交**公式转写员**（见 `agents.md`），每批 5–10 张；
3. 转写结果交**独立复核**（另一个 agent 或人），逐条对照原图；
4. 通过后写入 CSV，重新跑工序 1–2；
5. 记录：`md5 / latex / 审核状态 / 审核日期`。

## 绝对值、定界符等易错点

- `|…|`、`⌊…⌋`、`⌈…⌉`、`\left. … \right.`（空定界符）——视觉核对重点；
- 上下标：`Ê_s`、`N_RB,agg`、`F_edge,low`；
- 数字连写：`25` 不能被拆成 `2 5`；
- 引用误转：`Table 5.4.2-1` 不应变成 `$5 . 4 . 2 – 1$`。

## 与 PDF/图像识别型工具的关系

- 基于渲染图（PDF/图像）的公式识别属概率输出，**不可直接入库**；
- 有原始 OLE/MTEF 时**不要用 OCR**；
- 已知失败模式：丢失绝对值竖线、`ΔΔΔ`、数字带空格、把正文引用当公式、命令粘连（`\floorN`/`\lceilN`）、丢下标、空 `\begin{matrix}\end{matrix}`。

## 渲染工具

`TOOLS\eqrender\render_latex.js`：MathJax（TeX→SVG）+ resvg（SVG→PNG），离线可用。

```bash
node render_latex.js input.tex output.png
```
