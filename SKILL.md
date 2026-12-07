---
name: dremig-pptx
description: >-
  Generates clean, jargon-free, genuinely editable native PowerPoint (.pptx)
  presentations and speaker scripts for technical, engineering, and academic
  reports. Enforces outline confirmation before rendering, plain-language
  glossary translation, strict per-slide density caps, native OOXML tables,
  and exact template font preservation. Use whenever the user asks to create,
  revise, or template a PPT, PPTX, slide deck, research group update, paper
  talk, or technical review.
---

# Dremig PPTX Skill（高信噪比原生汇报幻灯片工作流）

把结构化技术工作转换成**外部听众秒懂、高留白、真原生可编辑**的 `.pptx` 与配套讲稿。**禁止大模型手算裸 SVG 像素坐标**；大模型只负责提炼结论与填写声明式 JSON 规格，由确定性脚本负责门禁审计、网格排版、原生 OOXML 生成与留白校验。

> **路径说明**：将 `<skill_dir>` 替换为本 `SKILL.md` 所在目录的绝对路径。细则按需阅读 [references/narrative-rules.md](references/narrative-rules.md) 与 [references/spec-schema.md](references/spec-schema.md)。

---

## 强制四步门禁工作流

### Gate 1 · 大纲、口径与受众词典锁定（**必停等待确认**）

在生成任何 `.json` 或 `.pptx` 文件前，必须先读清实验产物/数据，并在对话中只输出一页结构化大纲方案供用户拍板：

1. **聊天噪音隔离**：排障过程（OOM、单测数、临时报错、`404`/重试日志、半截运行状态）默认**不进入汇报**，除非用户明确点名要讲工程排障。
2. **受众词典映射表**：列出 `代码/仓库内部黑话 → 听众大白话`（例如 `Stage 03` → `冷热数据分层改造`、`hot_shard_mgr` → `热点分片无锁调度器`）。正文页**不得出现未翻译的内部代号、文件名、CLI flag 或字母+数字缩写**。
3. **动作标题 + 版式排布表**：每页标题必须是 `对象/实验 + 具体数字 + 判断`（≤ 24 字），并标注拟选版式原型（相邻内容页禁止重复同一种版式）。
4. **明确暂停**：**在用户回复同意大纲之前，禁止进入 Gate 2 与 Gate 3。**

---

### Gate 2 · 确定性内容与密度审计（不通过禁止导出）

按 [references/spec-schema.md](references/spec-schema.md) 写出 `deck_spec.json` 后，先执行静态校验：

```bash
python3 "<skill_dir>/scripts/lint_spec.py" "<work_dir>/deck_spec.json"
```

校验器硬拦截（非零退出）：
- **字数与密度**：`metrics_evolution` / `data_table` `<= 320` 字，其余内容页 `<= 240` 字；标题 `<= 24` 字，导语 `<= 56` 字，单条 bullet `<= 68` 字，代码片段 `<= 8` 行，单页胶囊标签 `<= 5` 个。
- **版式防重**：连续两页使用相同内容版式即报错（消灭千篇一律套娃卡片墙）。
- **反黑话 & 反 AI 喜报腔**：拦截 `Stage 0x`、`R1-R3`、`M1-M4`、`*.py`、`--flag`、“队列中/进行中/HTTP 404/OOM”，以及“闭环、赋能、物化、高难突破、显著、锐减、抓手”等空泛词（需在 `meta.allowed_terms` 显式豁免的专有名词除外）。

---

### Gate 3 · 原生 OOXML 编译与结构校验

- 若用户提供了参考母版 `.pptx`，可先探查其版式与字体：`python3 "<skill_dir>/scripts/inspect_template.py" "<template.pptx>"`。
- 编译生成原生 `.pptx`（真表格 `<a:tbl>`、统一 `<a:latin>`/`<a:ea>`/`<a:cs>` 字体、自动剥离超重 `.fntdata` 避免体积膨胀）与数字同源 `讲稿.md`：

```bash
python3 "<skill_dir>/scripts/build_pptx.py" "<work_dir>/deck_spec.json" \
  -o "<out_dir>/deck.pptx" \
  [--template "<template.pptx>"] \
  [--notes-out "<out_dir>/讲稿.md"]

python3 "<skill_dir>/scripts/verify_pptx.py" "<out_dir>/deck.pptx" --spec "<work_dir>/deck_spec.json"
```

---

### Gate 4 · 缩略图渲染、留白率检测与人工看图

直接读取生成后的 `.pptx` XML 渲染逐页 PNG 与总览图，校验内容区背景留白率（`>= 42%`）：

```bash
python3 "<skill_dir>/scripts/render_preview.py" "<out_dir>/deck.pptx" -o "<work_dir>/preview"
```

**交付前最后一步**：用文件查看工具打开 `<work_dir>/preview/contact_sheet.png`（及任意触发低留白警告的页面 PNG）目检无重叠、无截断、风格清爽后，再向用户交付。
