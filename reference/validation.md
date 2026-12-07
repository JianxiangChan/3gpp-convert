# 验收标准

所有断言的参照物是**源 docx 的 XML**，不是另一个转换器的输出。

## 门禁定义

| 门禁 | 检查项 | 通过条件 |
|---|---|---|
| G0 入库 | 页数、表数、公式数 | 已记录且非零 |
| G1 转换 | 进程、输出 | 正常退出、md 非空 |
| G2 结构 | 表数 | `out == src` |
| | 每表行数、网格面积 | 逐表相等 |
| | 单元格文本 | 归一化后 diff = 0（白名单除外） |
| | 图片引用 | 100% 可解析 |
| | 公式 | `mapped + pending == total` |
| G3 公式 | 未映射清单 | 为空或全部有处置 |
| G4 仲裁 | 差异归因 | 100% 已归因 |
| G4.5 视觉 | mismatch/uncertain | 0 |
| G5 抽样 | 人工抽样 | 100% 通过 |

## 度量定义

**网格面积**：`sum(colspan × rowspan)` 覆盖所有 `<td>`；源侧为 `sum(gridSpan)` 覆盖所有 `<w:tc>`。两边必须相等（多行合并时源侧按每行计一次，HTML 用 rowspan 等价）。

**归一化文本 diff**：
1. 去掉 HTML 标签（`<sub>`、`<br/>` 等）；
2. 还原 HTML 实体（`&lt;` → `<`、`&amp;` → `&`）；
3. 删去所有空白；
4. 逐字符比较。

**已知转换白名单**（白名单之外的差异一律视为 bug）：

| 转换 | 说明 |
|---|---|
| `w:tab` → 空格 | 制表符转空格 |
| Symbol 字体 U+F0xx → Unicode | 如 `U+F044` → `Δ` |
| `&lt; &amp; &gt;` 转义 | HTML 安全 |
| `<br/>` | 单元格内多段落分隔 |
| HTML 标签（`<sub>`/`<sup>`） | 上下标表示 |
| 图片/OLE → PNG/LaTeX | 公式与图片的表示变化 |
| Word 自动编号/项目符号物化 | `w:numPr` 的编号/圆点未存于 `w:t`，转换器按编号定义物化为文字（如 `1. `、`- `）。文本比对中的编号 token 差异归入此项 |

## 不支持的内容（必须报告，不得隐藏）

`validation.json` 里有 `unsupported` 字段：

```json
"unsupported": {"textboxes": 30}
```

- **文本框**（`w:txbxContent`）：转换器不处理。验证时从正文比对中排除，但计数必须报告；
- 若文本框里是图内标注（常见于示意图），属于可接受；若含正文内容，必须在验收报告里列为未覆盖。

## 容差

- **字符级比较**：0 容差。
- **表格网格**：0 容差。
- **公式**：必须命中映射表；未命中即 fail，不设"大概相似"。
- **视觉对照**：`mismatch`/`uncertain` 一律 fail 并转人工。

## validation.json 结构

```json
{
  "docx": "path",
  "md": "path",
  "gates": {
    "tables": {"pass": true, "src": 35, "out": 35, "area_src": 37714, "area_out": 37714},
    "text":   {"pass": true, "diff_blocks": 0, "whitelisted": 12},
    "images": {"pass": true, "unresolved": 0},
    "equations": {"pass": false, "mapped": 21, "unmapped": 1}
  },
  "failures": [
    {"kind": "equation_unmapped", "md5": "...", "location": "clause 5.4.2A"}
  ]
}
```

## 常见失败与处置

| 现象 | 可能原因 | 处置 |
|---|---|---|
| 表数少 | 转换器漏 `w:tbl`（嵌套/文本框） | 修 `walk()`，加不支持标记 |
| 面积不等 | `gridSpan`/`vMerge` 处理错误 | 修 `table()` |
| 文本多出 | 空格/tab 处理 | 归入白名单或修规则 |
| 文本缺失 | `w:sym`/私有区字符被丢 | 补字体映射 |
| 图片解析失败 | rels 路径异常 | 检查 rels 映射 |
| 公式未映射 | 新公式 | 走工序 3 |
