---
name: dremig-pptx
description: >-
  Generates clean, jargon-free, genuinely editable native PowerPoint (.pptx)
  presentations and speaker scripts for technical, engineering, and academic
  reports. Enforces outline confirmation before rendering, audience terminology
  alignment, strict structural/density caps, native OOXML tables, and exact
  template font preservation. Use whenever the user asks to create, revise,
  or template a PPT, PPTX, slide deck, research group update, paper talk, or
  technical review.
---

# Dremig PPTX Skill（四重门禁原生汇报工作流）

将工程与科研工作转为**外部受众自明、高留白、真原生可编辑**的 `.pptx` 与同源讲稿。大模型**不得手算像素或 SVG 坐标**，只负责提炼结论与输出声明式 JSON；确定性 Python 脚本负责结构密度审计、网格排版、原生 OOXML 编译与留白校验。

> **路径说明**：将 `<skill_dir>` 替换为本 `SKILL.md` 所在目录的绝对路径。叙事边界见 [references/narrative-rules.md](references/narrative-rules.md)，JSON 字段与下游消费者见 [references/spec-schema.md](references/spec-schema.md)。

---

## 强制四步门禁工作流

### Gate 1 · 信息边界、术语对齐与大纲锁定（Agent + 用户，**必停**）

读取实验产物或原始材料后，**仅输出一页大纲方案供用户确认**，不得提前生成 `.json` 或 `.pptx`：

1. **信息边界裁剪**：调试排障流水账与未完成中间态默认不进入正文，仅当本次主题就是运维排障时保留；只引用已完成且可复核分母的数据。
2. **受众术语对齐**：列出不脱离当前代码仓就不自明的内部代号及听众可读表述（例如 `Stage 03` → `冷热双层缓存改造`、`hot_shard_mgr` → `热点分片无锁调度器`），写入 `meta.glossary` 供讲稿自动生成对照表。
3. **动作标题与版式节奏**：每页标题写明`对象 + 指标/对比 + 判断`（`<= 24` 字），并标注拟选版式（相邻内容页不得重复同一版式）。
4. **明确暂停**：**仅当用户确认大纲后，才可进入 Gate 2 与 Gate 3。**

---

### Gate 2 · 确定性结构与密度校验（`scripts/lint_spec.py`）

按 [references/spec-schema.md](references/spec-schema.md) 写出 `deck_spec.json` 后执行静态校验：

```bash
python3 "<skill_dir>/scripts/lint_spec.py" "<work_dir>/deck_spec.json"
```

校验器**只检查可证伪的结构、几何与视觉预算约束**（不使用词表或正则封杀词汇）：
- **Schema 与枚举**：校验必填字段、每类版式的元素数量上下限、`tone` 允许集合及 `table` 矩形齐整性（列数一致、`col_weights` 正数匹配、`highlight_rows` 索引不越界）。
- **密度与节奏**：`metrics_evolution` / `data_table` 可见字数 `<= 320`，其余内容页 `<= 240`；标题 `<= 24` 字、导语 `<= 56` 字、表格单元格 `<= 30` 字、普通条目 `<= 68` 字；代码片段最多 1 块且 `<= 8` 行；单页胶囊 `<= 5` 个；相邻内容页版式不得重复；讲稿非空（内容页 `>= 25` 字）。

---

### Gate 3 · 原生 OOXML 编译与结构校验（`build_pptx.py` + `verify_pptx.py`）

- 若提供了参考母版 `.pptx`，先只读探查尺寸、角色页索引与主字体：`python3 "<skill_dir>/scripts/inspect_template.py" "<template.pptx>"`。
- 编译生成原生 `.pptx`（真 `<a:tbl>` 表格、`<a:latin>/<a:ea>/<a:cs>` 同字族绑定、超重 `.fntdata` 自动剥离）与数字、术语同源的 Markdown 讲稿：

```bash
python3 "<skill_dir>/scripts/build_pptx.py" "<work_dir>/deck_spec.json" \
  -o "<out_dir>/deck.pptx" \
  [--template "<template.pptx>"] \
  [--notes-out "<out_dir>/讲稿.md"]

python3 "<skill_dir>/scripts/verify_pptx.py" "<out_dir>/deck.pptx" --spec "<work_dir>/deck_spec.json"
```

---

### Gate 4 · 缩略图渲染、留白检测与人工目检（`render_preview.py`）

直接解析生成后的 `.pptx` XML 渲染逐页 PNG 与 `contact_sheet.png`，测算每张内容页内容区背景留白率（`>= 42%`）：

```bash
python3 "<skill_dir>/scripts/render_preview.py" "<out_dir>/deck.pptx" -o "<work_dir>/preview"
```

**交付前检查**：读取 `<work_dir>/preview/contact_sheet.png` 及告警单页 PNG，目检无文字截断、无重叠后向用户交付 `.pptx` 与讲稿。
