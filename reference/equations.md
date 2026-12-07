# 公式处理规范

## 公式的三种来源

| 来源 | 判定 | 处理方式 | 确定性 |
|---|---|---|---|
| **OLE + MTEF**（Equation 3.0） | `w:object` + `embeddings/oleObject*.bin` | 首选：解析 MTEF → LaTeX | 高 |
| **纯图片**（`w:pict` / `w:drawing`） | 无 MTEF | 渲染 PNG + `md5 → LaTeX` 映射表 | 一次性人工后确定 |
| **OMML**（`m:oMath`） | 公式即 XML | 直接转换 | 高（工具待实现） |

3GPP 的 36 系列（含 R17）仍以 Equation 3.0 为主，OMML 很少；不要假设"新版就没有 WMF"。

## 映射表格式

`eq_<spec>.csv`，两列：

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
