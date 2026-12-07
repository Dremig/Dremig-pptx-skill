---
name: dremig-pptx
description: >-
  Generates clean, jargon-free, genuinely editable native PowerPoint (.pptx)
  presentations and speaker scripts for technical, engineering, and academic
  reports. Enforces outline confirmation before rendering, plain natural
  language without coined contractions, deterministic structural/geometric
  verification, native OOXML tables, and exact template font preservation. Use
  whenever the user asks to create, revise, or template a PPT, PPTX, slide
  deck, research group update, paper talk, or technical review.
---

# Dremig PPTX Skill（四重门禁原生汇报工作流）

将工程与科研工作转为**外部受众自明、零溢出、真原生可编辑**的 `.pptx` 与同源讲稿。大模型**不得手算像素或 SVG 坐标**，只负责提炼结论与输出声明式 JSON；确定性 Python 脚本负责结构契约检验、网格排版、原生 OOXML 编译与实际渲染边界溢出检查。

> **路径说明**：将 `<skill_dir>` 替换为本 `SKILL.md` 所在目录的绝对路径。叙事边界见 [references/narrative-rules.md](references/narrative-rules.md)，JSON 字段与下游消费者见 [references/spec-schema.md](references/spec-schema.md)。

---

## 强制四步门禁工作流

### Gate 1 · 信息边界、术语对齐与大纲锁定（Agent + 用户，**必停**）

读取实验产物或原始材料后，**仅输出一页大纲方案供用户确认**，不得提前生成 `.json` 或 `.pptx`：

1. **信息边界裁剪**：调试排障流水账与未完成中间态默认不进入正文，仅当本次主题就是运维排障时保留；只引用已完成且附带完整分母的数据。
2. **自然口语与术语对齐**：把不脱离代码仓就不自明的内部代号映射为外部同行一目了然的自然短语，并写入 `meta.glossary` 供讲稿自动生成对照表。**严禁自造电报式缩略词（不得把“给定崩溃信息后修复”压缩成“给栈修”，把“走通多跳路径”压缩成“通多跳路”）；版面装不下时应精简并列条目或下沉细节到讲稿。**
3. **动作标题与版式节奏**：每页标题写明`对象 + 指标/对比 + 判断`，并标注拟选版式（相邻内容页不得重复同一版式）。
4. **明确暂停**：**仅当用户确认大纲后，才可进入 Gate 2 与 Gate 3。**

---

### Gate 2 · 确定性结构契约校验（`scripts/lint_spec.py`）

按 [references/spec-schema.md](references/spec-schema.md) 写出 `deck_spec.json` 后执行静态校验：

```bash
python3 "<skill_dir>/scripts/lint_spec.py" "<work_dir>/deck_spec.json"
```

校验器**只检查可证伪的结构契约与版式槽位约束**（不设硬编码字数上限、行数上限或词表过滤）：
- **Schema 与槽位基数**：校验必填字段、每类版式在排版函数内的槽位基数（如 `kpis` `1..4`、`columns` `2..4`、`stages` `2..5`）、`tone` 允许枚举、至少有讲稿备注以及 `table` 矩形齐整性（列数一致、`col_weights` 正数匹配、`highlight_rows` 索引不越界）。
- **版式防重**：相邻内容页不得重复同一版式。字数统计仅作为观察输出，不作门禁截断。

---

### Gate 3 · 原生 OOXML 编译与包校验（`build_pptx.py` + `verify_pptx.py`）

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

### Gate 4 · 缩略图渲染、2D 溢出校验与目检（`render_preview.py`）

按 `<p:sldIdLst>` 播放顺序直接读取 `.pptx` XML 渲染逐页 PNG 与 `contact_sheet.png`，**按实际字号与渲染字宽检测每个文本框、单元格与不折行标题是否越界溢出**（存在溢出即非零退出），同时记录留白率观察值：

```bash
python3 "<skill_dir>/scripts/render_preview.py" "<out_dir>/deck.pptx" -o "<work_dir>/preview"
```

若报告存在实际几何溢出，应精简过长的并行要点、调整 `col_weights` 或移入讲稿，**不得靠造生僻简称凑宽度**；确认 `<work_dir>/preview/contact_sheet.png` 目检清爽后再向用户交付。
