# 数据契约（JSON / CSV）

所有工序只通过下列工件通信。

## manifest.json

```json
{
  "spec": "36.521-1",
  "release": "16",
  "version": "16.9.0",
  "source": {"path": "...docx", "sha256": "...", "format": "docx", "pages": 35},
  "stats": {"tables": 18, "ole": 44, "embeddings": 22, "media": 25}
}
```

## validation.json

```json
{
  "docx": "...", "md": "...",
  "gates": {
    "tables": {"pass": true, "src": 18, "out": 18, "area_src": 37714, "area_out": 37714},
    "text": {"pass": true, "diff_blocks": 0, "whitelisted": 7},
    "images": {"pass": true, "unresolved": 0},
    "equations": {"pass": false, "mapped": 1, "unmapped": 0}
  },
  "failures": [
    {"kind": "equation_unmapped", "md5": "...", "location": "clause 5.4.2A"}
  ]
}
```

## pairs.json（visual_pairs.py 产出）

```json
[
  {"id": "E1", "type": "equation", "md5": "9277...", "pair": "dir\\eq00_pair.png"},
  {"id": "F1", "type": "figure", "caption": "Figure 5.4.2-1", "pair": "dir\\fig00_pair.png"}
]
```

## verdicts.json（视觉核对员产出）

```json
[
  {"id": "E1", "verdict": "mismatch",
   "differences": ["分子缺少绝对值竖线"],
   "evidence": "−0.1 与 BW_Channel(1) 之间"}
]
```

`verdict ∈ {match, mismatch, uncertain}`；`mismatch/uncertain` 必须转人工。

## findings.json（差异仲裁员产出）

```json
{
  "findings": [
    {"id": "F-001", "kind": "converter_bug", "location": "§5.4.1A",
     "evidence": "源:0.5Δf1 输出:0.5f1", "action": "补 Symbol 字体映射"}
  ]
}
```

`kind ∈ {converter_bug, known_transform, unsupported, source_anomaly}`。

## eq_proposals.csv（公式转写员产出）

```csv
md5,latex
9277a9cd...,\mathrm{...}
```

无法确定时 `latex` 留空，原因写 `notes.txt`。

## eq_<spec>.csv（正式映射表）

```csv
md5,latex
9277a9cd...,\mathrm{Nominal\ channel\ spacing}=...
```

- 只收经复核的条目；
- 任何修改都要跑工序 7 回归；
- 建议另存 `eq_<spec>.audit.csv`：`md5,latex,source,reviewer,date`。
