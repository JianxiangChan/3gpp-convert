# MTEF 解析器验证记录

验证对象：`mtef2latex.py` 对 36.521-1 (a20) 三个分册的公式解析结果，
对照 `scripts/equations.csv`（既有 AI 转写映射）与源 WMF 渲染图。

## 语料与命令

```bash
python -I scripts/mtef_compare.py \
  .../36521-1-a20_s00-s07.docx \
  .../36521-1-a20_s08.docx \
  .../36521-1-a20_s09-sAnnexes.docx \
  --eq-map scripts/equations.csv --out mtef_report.csv
```

## 结果（按图片 md5 去重）

| 指标 | 数量 |
|---|---|
| 唯一公式对象（含 ProgID 被截断的 `Microsoft` 对象） | 213 |
| 成功解析（MTEF v3/v5） | 213 / 213 |
| 解析错误 | 0 |
| 已在 `equations.csv` 中（mapped） | 204 |
| └ 逐字一致（exact） | 89 |
| └ 语义一致、写法归一后一致（equiv） | 87 |
| └ 仍有差异（mismatch） | 28 |
| 未映射（nomap，可自动提案） | 9 |

`equiv` 的归一化只去掉排版差异：空白、`\left/\right`、`\mathrm/\operatorname` 包装、
单 token 花括号、`\le/\leq`、`\cdot` 等别名、`\prime` 与 `'`、`matrix/array` 环境差异。
字母大小写、符号、上下标位置等一律保留。

## 已人工核对源图的 mismatch（均为既有映射抄错）

以下条目逐一渲染源 WMF/PNG 核对，MTEF 解析结果与源图一致：

| md5 前缀 | 既有映射 | MTEF 解析 | 源图确认 |
|---|---|---|---|
| `0d80a95235` | `\hat{E}_{S}` | `\hat{E}_{s}` | 小写 s |
| `2ebd6f5cc4` / `a333e342c4` / `bcc9b710aa` | `...(j)` | `...^{(j)}` | `(j)` 为上标（字号较小但位置抬高） |
| `c26272dbad` | `R_{ot}` | `I_{ot}` | 大写 I |
| `9939340a7a` | `PDSCH_{i\_RA}` | `PDSCH_{i}\_RA` | `_RA` 在基线上，不在下标内 |
| `a4656e3eea` / `3559cdbfb9` | `v` | `\upsilon` | 希腊字母 υ，不是拉丁 v |
| `5a2e9d5aae` | `l_{or}` | `I_{or}` | 大写 I |
| `12038878e3` | `z'` | `Z'` | 源图大写 Z |
| `3a54e10267` | `c_1` | `c_l` | 源字符为 `0x006C 'l'`；同族公式均作 `c_l` |
| `5095d90efd` | 补了 `)` | 无 `)` | 源图本身缺右括号 |

## OLE 与缓存 WMF 不一致（需复核员裁决）

以下公式的 `Equation Native` 与 Word 缓存的显示图在**大小写**上不一致，
说明文档中的公式对象可能被编辑过而显示缓存未更新：

| md5 前缀 | OLE 字符 | 缓存图显示 | MTEF 输出 |
|---|---|---|---|
| `95e2fbf757` | `s` (0x73) | `S` | `T_{s}` |
| `b2c521c0bf` | `c` (0x63) | `C`（字形待复核） | `c_{l}` |
| `0630d8b677` | `c` (0x63) | `C`（字形待复核） | `c_{h}` |

处理原则：**以复核员对照原图的判断为准**。若认为应遵循显示图，则把该条
加入人工确认映射（覆盖 MTEF 提案）；若认为 OLE 结构更可信，则保留提案。
此类条目必须在 `findings.json` / 验收报告中显式记录，不得静默选择。

## 覆盖边界：哪些公式没有 MTEF

本文档族中 MTEF 覆盖 213 个 OLE 公式；另有一批公式或类公式对象不是 MTEF：

| 载体 | 数量 | 说明 |
|---|---|---|
| 独立 `w:pict` 公式图片 | s08 7 张、s09 约 19 张 | 直接粘贴的公式图片，无 `Equation Native`；当前按普通图片输出，只能走 md5→LaTeX 映射/人工转写 |
| Mathcad OLE 对象 | 1 | 无 `Equation Native`（与 EVM/PRACH 相关） |
| `Word.Picture.8` / `Word.Document.8` OLE | 27 | 图形、框图、频谱图，不是公式 |
| OMML（`m:oMath`） | 0 | 该文档族未使用；后续已在 `docx2md.py` 实现（见 `equations.md`） |

另外：

- s09 有 18 个 OLE 对象的 ProgID 被写成 `Microsoft`（不是 `Equation.3`），但**带 `Equation Native` 流**。
  旧版 `eq_inventory.py` / `mtef_compare.py` 按 ProgID 过滤会漏掉它们；已改为按流判断。
  其中 9 个是 `equations.csv` 里没有的新公式（`\Delta\tilde{c}`、EVM_PRACH 系列等），
  现在会被 `mtef_propose.py` 自动提案。
- 纯图片公式若要与 MTEF 结果复用，只能：渲染图片 → 转写一次 → 写入 `equations.csv`（md5 键控）。
  MTEF 无法直接解析它们。

## 剩余非错误差异（排版/结构选择）

- 斜杠分式：源图 `α^{1/9}`（斜杠），既有映射写成 `\frac{1}{9}`（堆叠）；
  MTEF 输出保留斜杠（`tmSLFRACT` / v5 `tvFR_SLASH`）。
- 多行大括号：源公式为多行 PILE，既有映射压成一行；MTEF 保留 `array` 结构。
- 向量粗体：源图 `I` 为粗体（`fnVECTOR`），MTEF 输出 `\mathbf{I}`，映射漏了粗体。
- 行向量/矩阵：源为 MATRIX/PILE，映射用 `\;` 分隔。
- 文本样式：`\mathrm` 的覆盖范围不同（如 `0.015` 逐字包 `\mathrm`），语义与渲染一致。

## 已知限制

- **MTEF v3** 是主路径，已覆盖 36 系列 Equation 3.0 的常见结构；
  **v5**（MathType 4+）已实现核心记录（定义记录、EQN_PREFS、脚本模板、
  BigOp、矩阵），语料中仅少量 v5 公式，覆盖面仍有限。
- **v1/v2**（8-bit 字符）、**v4**（MathType 3.5）未单独验证；遇到时解析器按 v3 处理，
  可能失败。
- 部分不常见模板只是近似映射：长除法、interval 围栏、Dirac、box/jstatus、
  HBRACK；RULER 制表位、矩阵分隔线、nudge 偏移、颜色均被忽略（不影响语义，
  但可能丢失版式）。本文档族未触发 `[TMPL n]` 回退，其他文档可能出现。
- 纯图片公式（无 `Equation Native`）仍需 `md5 → LaTeX` 映射或人工转写。
- OMML（`m:oMath`）当时未实现；后续已在 `docx2md.py` 中实现确定性 OMML→LaTeX，
  视觉核对须用 Microsoft Word 导出的 PDF（见 `equations.md`）。
- 极少数“仅字号、不下沉”的 TYPESIZE SUB 连续段，LaTeX 无法表达字号，
  只能保留内容、丢弃字号（不影响语义）。
- 源文档自身不一致（缺右括号、同一记号大小写混用、OLE 与缓存图不一致）
  按源对象忠实输出，不做跨公式修正。

---

## 36521-1-g90（新 release）复检

同一套方法在 g90 的 11 个分册上复跑（2026-12-07）：

| 指标 | 数量 |
|---|---|
| 唯一公式对象 | 459 |
| 成功解析 | 459 / 459（0 错误、0 回退标记） |
| MTEF v3 / v5 | 429 / 30 |
| 已在 `equations.csv`（mapped） | 455 |
| └ exact / equiv | 188 / 192（83.5%） |
| └ override（OLE/显示图冲突，按显示图） | 6 |
| └ mismatch | 69 |
| 新公式（nomap，已生成提案） | 4 |

- 4 个新公式：`R_{max}`、`\overline{EVM}_{PRACH}`、`\overline{EVM}_{PRACH,low}`、
  `EVM_{PRACH,final}`；提案已写入对应 `_work/eq_work/mtef_proposals.csv`。
- mismatch 中已用源图确认的既有映射错误：`RBW`→实为 `RIV`、`P_B`→实为 `\rho_B`、
  `\delta`→实为 `\sigma`、`V`→实为 `\gamma`、`J(f)`→实为 `I(f)`、
  `\hat{I}_{or}(1)`→实为 `\hat{I}_{or(1)}`、`N_{zc}`→实为 `N_{ZC}` 等。
- g90 中 **OLE 与缓存 WMF 不一致**比 a20 更明显：`/0.4` vs 显示 `/0.5`、
  `0.9541` vs 显示 `0.9000`、分母后 OLE 为 `'` 而显示为 `,`、
  `EVM_PRACH,high` vs 显示图文字重叠。
  裁决规则：**以显示图为准**（`equations.csv` 本来就存显示值），冲突登记在
  `_mtef_check/mtef_conflicts.csv`；`--conflicts` 后标为 `override`，不再算未处理 mismatch。
  `d50ee2a2a7` 显示图文字重叠，保留 `manual` 待人工确认。
  典型：NOTE 18（页码 2511）显示 `/0.5`、OLE 存 `/0.4`，疑似从旧 0.4 公式复制后
  只改了显示、未更新 OLE。
- 非 MTEF 载体：OMML 0；独立 `w:pict` 1509（绝大多数为图/框图/截图，公式图片需抽查）；
  `Word.Picture.8` 75、`Word.Document.8` 5、`Visio.Drawing.15` 3、Mathcad 1。
- 本次新增解析/归一化修正：v5 矩阵 PUA `EF02/EF04` 列分隔符、`...`→`\ldots`、
  U+00B4→`'`、U+22F1→`\ddots`、嵌套 `\mathrm{...}` 解包、`\bmod`、
  `bmatrix/pmatrix/vmatrix/aligned` 环境、上下标顺序等。

完整逐分册报告：`D:\ShaneChen\3GPP\36521-1-g90\_mtef_check\summary.md`
（原始数据 `report.csv`、`a20_report.csv`；逐分册 `mtef_check.csv` / `mtef_proposals.csv`）。
