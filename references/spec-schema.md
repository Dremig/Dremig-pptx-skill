# `deck_spec.json` 声明式规格文档

`scripts/build_pptx.py` 与 `scripts/lint_spec.py` 消费统一的 JSON 规格文件。大模型无需编写任何 pixel/EMU 坐标、XML 标签或样式字符串。

## 1. 顶层字段

```json
{
  "meta": {
    "title": "完整主标题（用于封面与讲稿）",
    "subtitle": "副标题 / 场合与日期",
    "author": "汇报团队或个人",
    "date": "2026.12",
    "short_title": "页眉/页脚简称",
    "glossary_translations": {
      "内部术语": "听众大白话"
    },
    "allowed_terms": ["RocksDB", "gRPC", "NVMe", "P99"]
  },
  "slides": [ ... ],
  "qa": [
    {"question": "追问问题", "answer": "简明口播回答"}
  ],
  "sources": [
    "数据与实验出处说明"
  ]
}
```

- `allowed_terms`：明确登记的开源工具名、系统缩写或专有名词（不会触发黑话检测）；不得用来豁免 `Stage 03`、`R1-R3`、`*.py` 等内部工程代号。

---

## 2. 10 种内置版式 Schema

### 2.1 `cover` / `toc` / `closing`（结构页）
```json
{"layout": "cover", "title": "...", "subtitle": "...", "author": "...", "date": "...", "notes": "..."}
{"layout": "toc", "title": "目录", "items": ["第一部分标题", "第二部分标题"], "notes": "..."}
{"layout": "closing", "title": "谢谢聆听", "subtitle": "请各位老师批评指正", "notes": "..."}
```

### 2.2 `metrics_evolution`（顶部 3–4 指标卡 + 左下原生表 + 右下 3 点收敛判断）
- 字数上限：`<= 320` 字。
```json
{
  "layout": "metrics_evolution",
  "title": "页面主标题（<=24字）",
  "takeaway": "一句话核心总结横幅（<=56字）",
  "kpis": [
    {"value": "11 ms", "label": "热点读 P99 延迟", "detail": "较改造前下降 77%", "tone": "blue"}
  ],
  "table": {
    "title": "左下对照表标题",
    "headers": ["环节", "原假设", "实测结果", "调整方案"],
    "rows": [["...", "...", "...", "..."]],
    "footnote": "可选简短注脚"
  },
  "summary": {
    "title": "右下结论栏标题",
    "items": [{"heading": "要点小标", "text": "要点正文（<=68字）"}]
  },
  "notes": "口播讲稿..."
}
```

### 2.3 `data_table`（全宽原生表格 + 底部双结论卡）
- 字数上限：`<= 320` 字。
```json
{
  "layout": "data_table",
  "title": "...",
  "takeaway": "...",
  "table": {
    "headers": ["列1", "列2", "列3", "列4"],
    "rows": [["...", "...", "...", "..."]],
    "highlight_rows": [1],
    "col_weights": [1.3, 1.8, 0.9, 2.2]
  },
  "cards": [
    {"title": "左下结论标题", "tone": "blue", "bullets": ["简短结论1", "简短结论2"]},
    {"title": "右下结论标题", "tone": "amber", "bullets": ["简短结论1", "简短结论2"]}
  ],
  "notes": "..."
}
```

### 2.4 `pipeline_flow`（白底横向 3–5 步带编号流程链 + 底部 3 个说明卡）
- 字数上限：`<= 240` 字。
```json
{
  "layout": "pipeline_flow",
  "title": "...",
  "takeaway": "...",
  "steps": [
    {"title": "步骤名", "subtitle": "核心动作简述", "tone": "blue"}
  ],
  "feedback_note": "可选流程闭环/反馈箭头说明（<=45字）",
  "cards": [
    {"title": "要点1", "body": "机制与边界说明（<=68字）", "tone": "blue", "dashed": true}
  ],
  "notes": "..."
}
```

### 2.5 `case_walkthrough`（单案例左右解剖 + 底部 4–5 步过程条）
- 字数上限：`<= 240` 字；最多 `1` 个 `code` 块（`<= 8` 行、`<= 66` 字符/行）。
```json
{
  "layout": "case_walkthrough",
  "title": "...",
  "takeaway": "...",
  "left": {
    "badge": "案例源头 / 改动机制",
    "tone": "blue",
    "bullets": ["机制说明1", "机制说明2"],
    "code": ["line 1", "- old", "+ new"]
  },
  "right": {
    "badge": "目标验证 / 实测表现",
    "tone": "green",
    "bullets": ["现象1", "现象2"],
    "callout": {"title": "关键结论", "text": "一句话对比结果", "tone": "amber"}
  },
  "trace_steps": [
    {"title": "步骤", "text": "简短结果"}
  ],
  "notes": "..."
}
```

### 2.6 `stage_funnel`（4–5 列并排漏斗/分阶段递进卡 + 底部横幅）
- 字数上限：`<= 240` 字。
```json
{
  "layout": "stage_funnel",
  "title": "...",
  "takeaway": "...",
  "stages": [
    {"label": "阶段", "metric": "数量", "bullets": ["说明1", "说明2"], "tone": "blue"}
  ],
  "footer": {"title": "综合发现", "text": "一句话规律或文献对照"},
  "notes": "..."
}
```

### 2.7 `column_attribution`（3–4 个高留白竖列归因卡 + 底部结论胶囊）
- 字数上限：`<= 240` 字。
```json
{
  "layout": "column_attribution",
  "title": "...",
  "takeaway": "...",
  "columns": [
    {"title": "归因1", "body": "机制解释...", "evidence": "实证或文献对比...", "pill": "一句话定性", "tone": "amber"}
  ],
  "notes": "..."
}
```

### 2.8 `roadmap_checklist`（4 卡阶段计划 `cards` 或双区勾选清单 `checklists`）
- 字数上限：`<= 240` 字。
```json
{
  "layout": "roadmap_checklist",
  "mode": "cards",
  "title": "...",
  "takeaway": "...",
  "cards": [
    {"title": "事项1", "body": "具体做法...", "status": "下双周目标", "tone": "blue"}
  ],
  "notes": "..."
}
```
当 `mode` 为 `"checklists"` 时改为 `"sections": [{"title": "...", "items": [{"label": "标题", "text": "内容"}]}]`。

---

## 3. 允许的 `tone` 枚举
`"blue"` · `"navy"` · `"green"` · `"amber"` · `"slate"`（自动映射至干净克制的浅底深字配色，禁止任意高饱和刺眼渐变）。
