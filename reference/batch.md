# 批量 / 语料模式

单文档模式（`工序 0–5`）适合一次处理一册；一个规范族（如 R14）有几十个文档时，
用批量模式把单位从“一个 STEM”提升到“一个根目录”，避免为每个文档单独开窗。

批量模式仍然遵守同一条硬规则：**转换/校验/合并只用脚本，agent 只做视觉判断**。

---

## 1. 目录约定

```
ROOT\                          # 例如 D:\ShaneChen\3GPP\R14
  36101-er0\
    36101-er0_s00-07.docx
    36101-er0_s00-07_docx2md.md        # 脚本生成
    36101-er0_s00-07_docx2md_media\
    36101-er0_s00-07_work\             # 脚本生成
  36133-eo0\
  ...
  corpus\                              # 批量模式的共享工件
    corpus_report.json
    review_queue.csv
    src_render\<md5>.png
    tex_render\<md5>.png
    tex_items.json
    sheets\
      manifest.csv
      sheet_*.png / sheet_*.csv        # mtef / image / figure 拼版
      hard\<md5>.png                   # 长公式单条
    assignments\assign_XXX.json
    reviews\                           # 复核 agent 写这里
    corrections.csv                    # 可选：人工覆盖
    unresolved.json
    acceptance\<stem>.md
    验收总览.md
```

最终交付物仍是每个文档的 `<stem>_docx2md.md` + `_docx2md_media/`；`corpus/` 可整体丢弃。

---

## 2. 命令

```powershell
$ROOT  = "D:\ShaneChen\3GPP\R14"
$TOOLS = "D:\ShaneChen\YB3\系统框架\.claude\skills\3gpp-convert\scripts"

# 1) 准备：.doc -> .docx、转换、校验、清点、去重、渲染、拼版、分配
python -I "$TOOLS\batch_prepare.py" "$ROOT" --workers 4

# 2) 复核：一个会话里按 corpus\assignments\*.json 起子 agent（见第 5 节）
#    先跑 OMML 去重（见 5.0），复核后跑 dup_verdicts.py 补齐重复项
python -I "$TOOLS\dedupe_omml.py" "$ROOT"
python -I "$TOOLS\dup_verdicts.py" "$ROOT"

# 3) 收尾：合并 verdict -> equations.csv，重转全部文档，写验收
python -I "$TOOLS\batch_finalize.py" "$ROOT"

# 4) 图片公式扫描：找出被误判为 figure 的大尺寸图片公式
python -I "$TOOLS\scan_picture_formulas.py" "$ROOT"
#    按 corpus\picture_scan\assignments\*.json 起图片分类员；formula 才转写，
#    转写 -> 渲染复核 -> equations.csv -> 重转
```

常用开关：

| 开关 | 作用 |
|---|---|
| `--skip-doc2docx` | 跳过 `.doc` 转换（已转好时） |
| `--review-mapped` | 连已映射公式也放进复核队列（默认只复核未映射） |
| `--no-omml` | 跳过 OMML 对照（文档没有 OMML 时） |
| `--only SUBSTR` | 只处理名字含 SUBSTR 的规范/文件（调试用） |
| `--max-items N` | 限制队列条目数（调试用） |
| `--no-convert` | 复用已有 md/校验，跳过转换（调试用） |

`batch_finalize.py`：

| 开关 | 作用 |
|---|---|
| `--no-reconvert` | 只合并/汇总，不重转（调试用） |
| `--eq-map PATH` | 指定映射表（默认 skill 的 equations.csv） |
| `--workers N` | 重转并发数 |

---

## 3. review_queue.csv

```csv
id,kind,md5,mtef_hash,latex,context,docx,stem,state,image
MTEF-ab657f30f2,mtef,fe6aa035...,ab657f30...,"\tilde{P}_{CMAX,c}",...,36321-ed0.docx,36321-ed0,ok,
IMG-92ecc26da73a,image,92ecc26d...,,,...,36306-ec0.docx,36306-ec0,,
FIG-8f2c0633baeb,figure,8f2c0633...,,,...,36306-ec0.docx,36306-ec0,,
```

- `kind`：`mtef`（有 MTEF 提案）、`image`（无 MTEF 的图片公式，需要转写）、`figure`（插图）。
- `mtef` 按 **MTEF 流哈希**去重：同一公式跨规范只出现一次。
- `image` / `figure` 按图片 md5 去重。
- 已映射、与 OLE 同图的图片不会入队；cover 不入队。
- `state`：`ok` 或 `error`（MTEF 解析失败，需要人工转写）。

---

## 4. 拼版

`compose_sheets.py` 产出：

| kind | 每张条数 | 布局 |
|---|---:|---|
| `mtef` | 10 | 左 SRC（显示图）、右 OUT（LaTeX 渲染） |
| `mtef` 长公式 | 1 | `hard/<md5>.png`，上 SRC 下 OUT |
| `image` | 4 | 仅 SRC，供转写 |
| `figure` | 6 | 仅 SRC，供插图核对 |

每张拼版有同名 CSV（`id,kind,md5,latex,context`），复核 agent 用它把行号映射回 id。

---

## 5. 复核（agent）

### 5.0 OMML 去重（必做）

OMML 公式在 3GPP 文档里高度重复（R17 38.133 实测 1071 条 → 343 个不同 LaTeX）。
复核前先跑：

```powershell
python -I %TOOLS%\dedupe_omml.py "$ROOT"
```

- 同一文档内 LaTeX 完全相同的条目只保留一条代表项，其余从 assignments 移除，
  映射写入 `corpus\omml_dupes.json`（`重复 id → 代表 id`）。
- 复核完成后、`batch_finalize.py` 之前跑 `python -I %TOOLS%\dup_verdicts.py "$ROOT"`，
  重复项继承代表项 verdict，evidence 记为 `duplicate of <代表 id> ...`，
  写入 `corpus\reviews\review_ZZ_dupes.json`；代表项漏审则重复项记为 `uncertain`。
- 这是"同一渲染器、同一公式只判一次"的规则，验收报告须注明；
  不同文档之间不做此去重（避免一个文档的排版差异被另一个文档的结论掩盖）。

`corpus/assignments/assign_XXX.json`：

```json
{"assignment":"A000","kind":"mtef","items":[
  {"kind":"mtef","id":"M001","image":"...\\sheet_001.png","csv":"...\\sheet_001.csv"}
]}
```

- 一个 assignment 通常 8 张拼版；`omml` 类型直接给 `Oxxx.png`（SRC 上 / OUT 下）。
- 主 agent 按 assignment 起子 agent；子 agent 只读分配给它的图片/CSV，返回紧凑 JSON。
- **不要**让主 agent 读图；它只合并 verdict。

复核输出写到 `corpus/reviews/*.json`：

```json
[
 {"id":"MTEF-ab657f30f2","kind":"mtef","verdict":"match",
  "differences":[],"evidence":"independent visual review"},
 {"id":"IMG-92ecc26da73a","kind":"image","verdict":"match",
  "latex":"N_{\\mathrm{sc}}^{\\mathrm{RB}}","differences":[],"evidence":"..."},
 {"id":"FIG-8f2c0633baeb","kind":"figure","verdict":"match",
  "differences":[],"evidence":"..."},
 {"id":"36306-ec0-O001","kind":"omml","verdict":"match",
  "differences":[],"evidence":"..."}
]
```

语义：

- `mtef`：`match` 表示接受队列里的 LaTeX 提案；`mismatch` 可附 `latex` 修正；没有修正则转人工。
- `image`：`match` 必须附 `latex`（看图转写），否则不并入映射。
- `figure` / `omml`：只记录 verdict；不写映射表。
- `uncertain` 一律进 `unresolved.json`。

批量复核 prompt 模板见 `agents.md` 的“批量复核员”。

---

## 6. 收尾

`batch_finalize.py`：

1. 读 `corpus/reviews/*.json` 与 `corpus/corrections.csv`；
2. 汇总 `mtef`/`image` 的 `latex` 为 delta；
3. **备份** `equations.csv`，合并（同 md5 不同 LaTeX 记为冲突、不覆盖），追加 `equations.audit.csv`；
4. 默认重转所有 `.docx`，重跑 `validate.py` / `lint_md.py`；
5. 写 `corpus/acceptance/<stem>.md` 与 `corpus/验收总览.md`，未处理项写 `unresolved.json`。

冲突与未处理项不会被静默接受；必须人工看 `unresolved.json` / `conflicts`。

---

## 7. 已知边界

- **图片公式**（`image`）没有 MTEF，必须看图转写；`mtef` 的结构自检帮不上。
- **空 LaTeX 的 OMML**（公式里只有一个空格之类）：`compose_omml.py` 直接跳过、不入对账队列，也不计为缺陷；若要统计，以 manifest 行数与 `locate.json` 条数之差为准。
- **某文档的 OMML 对账晚于 `batch_prepare` 产出**（例如 compose 因缺渲染中断后修复重跑）：用
  `python -I %TOOLS%\splice_omml_items.py "$ROOT" <stem>` 把该文档的 manifest 补进 assignments，再跑 `dedupe_omml.py`。
- **文本框 / 内嵌 Word 文档** 仍属于 `unsupported`；批量模式不会自动修复，验收报告要列出。
- **cover** 只转换、不复核。
- `--review-mapped` 打开后会把已映射公式也拉进队列，成本显著上升；默认关闭。
- 批量模式不替代 G5 人工抽样；各文档的 `sampling.md/html` 仍需按单文档流程生成/签字。
