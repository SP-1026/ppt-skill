# JSON 内容计划参考

编写内容计划或需要全部字段时读取。所有页面对象必须有 `type`；`replace_slide` 与 `insert_at` 互斥，页码均从 1 开始。

## 顶层字段

```json
{
  "title": "演示文稿标题",
  "deck_label": "页脚短标签，可选",
  "slides": []
}
```

`title` 同时写入文档属性。可选 `author`、`subject`、`keywords` 也写入文档属性。`slides` 至少包含一页。

## 页面定位

- 从零生成：按 `slides` 顺序创建页面。
- 模板替换：`"replace_slide": 3` 在原第 3 页重建内容，保留该页母版和版式。
- 插入新页：`"insert_at": 8` 使新页成为第 8 页，后续页面顺移。
- 省略定位字段：模板模式追加，从零模式按顺序创建。
- 模板模式必须提供 CLI `--template`；替换页码不能超出原页数，同一次构建不能重复替换同一页。

## 通用页面字段

普通页支持 `title`。`two_column`、`kpi`、`table` 额外支持可选 `takeaway`，用于一句行动或管理结论；不要用它重复标题。

## cover

```json
{
  "type": "cover",
  "title": "一句完整的核心判断",
  "subtitle": "季度、场景或资料口径",
  "author": "团队名",
  "date": "2026-10"
}
```

省略 `title` 时使用顶层标题。`subtitle`、`author`、`date` 可选。长标题可在语义边界使用 `\n` 主动平衡为两行，避免自动换行留下孤字。

## agenda

```json
{
  "type": "agenda",
  "title": "从结果复盘到行动落地",
  "items": [
    {"title": "经营结果", "description": "收入与质量同步改善"},
    {"title": "增长驱动", "description": "识别主要收入增量"}
  ]
}
```

支持 2–6 项；字符串项等价于只有 `title` 的对象。

## two_column

```json
{
  "type": "two_column",
  "title": "增长来自行业深耕，交付效率仍需改善",
  "left": {"heading": "有效做法", "bullets": ["要点一", "要点二"]},
  "right": {"heading": "待解决问题", "bullets": ["要点一", "要点二"]},
  "takeaway": "可选的一句行动结论"
}
```

每栏 1–5 条要点。

## kpi

```json
{
  "type": "kpi",
  "title": "收入与利润同步增长",
  "items": [
    {"label": "营业收入", "value": "1,280万", "delta": "同比 +18.2%", "note": "连续三个季度双位数增长"}
  ],
  "takeaway": "利润增速高于收入增速。"
}
```

支持 3–4 项；`delta` 与 `note` 可选。

## chart

```json
{
  "type": "chart",
  "title": "高价值客户成为主要收入增量",
  "chart_type": "column",
  "categories": ["金融", "制造", "科技"],
  "series": [
    {"name": "2025Q3", "values": [280, 190, 180]},
    {"name": "2026Q3", "values": [360, 240, 260]}
  ],
  "unit": "万元",
  "show_values": false,
  "number_format": "#,##0",
  "insight": {"heading": "金融贡献最大", "text": "一句有数据支撑的解释。"}
}
```

- `chart_type`：`column`、`bar`、`line`、`pie`、`doughnut`。
- 所有系列值数量必须等于分类数量；数值必须为数字，不得传带单位的字符串。
- `pie`、`doughnut` 只接受一个系列，分类不超过 6 个。
- `show_values` 默认 `false`；标签密集时保持关闭。
- `insight` 可选，提供时图表与右侧结论栏并排。

## table

```json
{
  "type": "table",
  "title": "重点区域表现分化",
  "columns": ["区域", "收入（万元）", "同比", "下一步"],
  "rows": [["华东", 420, "+22%", "加码行业标杆"]],
  "column_widths": [1.2, 1.8, 1.0, 2.5],
  "takeaway": "可选结论"
}
```

支持 1–6 列、1–7 行数据。`column_widths` 是相对权重，省略时首列与最后一列略宽。数字会先转换为字符串；需要可计算数据时使用图表数据源。

## timeline

```json
{
  "type": "timeline",
  "title": "下一季度以三项里程碑推动落地",
  "items": [
    {"date": "10月", "title": "锁定行业", "description": "完成客户分层"},
    {"date": "11月", "title": "复制打法", "description": "形成标杆案例"}
  ]
}
```

支持 3–6 项，按给出顺序排列。

## closing

```json
{
  "type": "closing",
  "title": "把增长质量转化为持续优势",
  "subtitle": "谢谢 · 欢迎讨论",
  "contact": "团队名 · 可选联系方式"
}
```

`subtitle` 与 `contact` 可选。

## 命令

```bash
python scripts/build_deck.py --plan plan.json --output deck.pptx
python scripts/build_deck.py --plan update.json --template template.pptx --output updated.pptx
```

可选参数：`--theme` 指定主题 JSON，`--layout` 指定模板新页版式名称。脚本会拒绝覆盖输入模板。
