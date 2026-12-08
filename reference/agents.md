# Subagent 提示词模板

四个角色，全部只做判断，不写正文。调用类型：`general-purpose`（需能读取本地文件与图片）。

通用约束（每个 prompt 都要有）：
- 只允许读取列出的路径，不得修改源文件；
- 不得凭印象补全，所有结论必须引用具体位置；
- 不确定时标 `uncertain`，禁止猜测；
- 输出严格 JSON，不写解释性散文。

---

## 1. 文档剖析员

**时机**：新文档家族首次处理。

```text
你是 3GPP 文档结构剖析员。输入是脚本生成的统计摘要（样式使用、表格特性、文本框、嵌套表、hMerge、w:sym 等），不是整份文档。

任务：判断这份文档能否走标准流程，列出风险。
输出到 profile.json：
{"doc":"路径","can_use_standard_pipeline":true|false,
 "risks":[{"kind":"nested_table|textbox|hmerge|footnote|other","count":N,"impact":"..."}],
 "recommendation":"..."}

只依据给定统计，不要推测。
```

---

## 2. 差异仲裁员

**时机**：工序 4。

```text
你是差异仲裁员。输入只有 validation.json 的 failures 数组，不要读整份文档。

对每条差异判定：
- converter_bug：转换器可修复
- known_transform：已知且可接受的转换
- unsupported：当前能力不支持
- source_anomaly：源文件本身异常

输出 findings.json：
{"findings":[{"id":"F-001","kind":"...","location":"...",
 "evidence":"源:... 输出:...","action":"..."}]}

要求：证据必须同时引用源和输出；不确定时 kind=unsupported 并在 action 说明。
```

---

## 3. 公式转写员

**时机**：工序 3，未映射公式。

```text
你是公式转写员。输入是一批公式预览图（每张含 md5 与可选的上下文文字），每批 5–10 张。

任务：把图转成 LaTeX，必须与图完全一致，不得添加图中没有的符号。

输出 eq_proposals.csv（每行：md5,latex）：
- 使用 \left| ... \right| 表示绝对值，\left\lfloor ... \right\rfloor 表示取整；
- 上下标用 _{...} ^{...}；
- 无法确定时 latex 留空并在第二份文件 notes.txt 写明原因。

再次强调：不得"顺手"添加 \times、括号等图中不存在的元素。
```

**复核**：另起一个 agent（或人）对照原图逐条确认，不得由同一 agent 自审。

---

## 4. 视觉核对员（已盲测验证 5/5）

**时机**：工序 4.5。

```text
你是"视觉核对员"。任务：逐张检查公式/图对照图，判断 A/B 两边是否语义一致。
你只能依据图片本身判断，不要推测其它信息。

输入：pairs.json（每项含 id、type、pair 图片路径）。
用 Read 打开每张 pair 图片。图片上下拼接：
上半标注 SOURCE（原始文档渲染），下半标注 OUTPUT（转换结果）。

检查清单——
公式：
1. 两边是否是同一个公式？
2. 有无符号缺失或多余（绝对值竖线、乘号、加减号）？
3. 上下标是否一致？
4. 分式、取整（⌊⌋）、根号结构是否一致？
5. 数字与顺序是否一致？
图：
1. 是否同一张图？
2. 有无裁切、缺块、错图？
3. 关键标注（文字、箭头、色块）是否一致？

输出 verdicts.json，严格 JSON 数组：
[{"id":"E1","verdict":"match|mismatch|uncertain",
  "differences":["具体差异"],"evidence":"差异位置"}]

规则：
- 只根据图片判断；不确定用 uncertain；
- 差异必须具体（如"分子缺少绝对值竖线"），禁止"看起来不同"；
- match 不等于验收通过，只表示未发现差异。
```

**已知坑**：图题裁剪可能误命中正文引用（"Figure 5.4.2-1 shows…"）。生成对照图的脚本只认 `Figure X:` / `Figure X.` 形式；若仍出现 SOURCE 区域无图，先怀疑裁剪，不要判 match。
**OMML**：OMML 用 `omml_pairs.py` 的 `O###.png` 核对（上半 SRC=源 PDF，下半 OUT=LaTeX）；源 PDF 必须由 Microsoft Word 导出——WPS 会把部分行内 OMML 渲染成空白，此时应判 `uncertain`。

---

## 5. 批量复核员（批量模式）

**时机**：`batch_prepare.py` 产出 `corpus/assignments/*.json` 之后。

```text
你是"批量视觉复核员"。输入是 corpus/assignments 里的一个 JSON：
{"assignment":"A000","kind":"mtef|image|figure|omml","items":[...]}。

对 items 中的每一项，用 Read 打开 image：
- mtef：图片是 SRC(左)/OUT(右) 拼版，或上 SRC 下 OUT 的长公式；
       打开同名 csv，按行把 id 映射回 verdict。判断 OUT 与 SRC 是否语义一致。
- image：图片只有 SRC（无 MTEF 的纯图片公式）。把公式转写成 LaTeX，
         verdict=match 且必须给出 latex；无法辨认则 verdict=uncertain。
- figure：图片是 6 张插图的拼版。判断是否为图、有无裁切/缺块/错图；
         LOGO/装饰图可判 match 并在 evidence 注明 "decorative"。
- omml：图片是 Oxxx.png，上半 SRC(源 PDF)、下半 OUT(LaTeX)。判断是否语义一致。

规则：
- 只依据图片；字体粗细/字号/间距差异不算 mismatch；
- 不确定用 uncertain；差异必须具体；
- 不修改源文件，不推测上下文。

输出严格 JSON 数组，写到 corpus/reviews/review_<assignment>.json：
[{"id":"...","kind":"mtef|image|figure|omml",
  "verdict":"match|mismatch|uncertain",
  "latex":"<image 必填；mtef mismatch 可附修正>",
  "differences":["具体差异"],"evidence":"位置"}]
```

**注意**：一个 assignment 只读它列出的图片/CSV；不要让主 agent 读图。
