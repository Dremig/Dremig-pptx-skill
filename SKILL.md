---
name: dremig-pptx
description: >-
  Generates clean, audience-readable, genuinely editable native PowerPoint (.pptx)
  and speaker scripts for technical, engineering, and academic reports. Enforces
  outline confirmation, visual-first code-diff/chart figures over dry text boxes,
  deterministic structural/2D-overflow verification, native OOXML tables, and
  zero-context blind audience review. Use whenever the user asks to create, revise,
  or template a PPT, PPTX, slide deck, research group update, or technical review.
---

# Dremig PPTX Skill

将工程与科研材料整理为结构清晰、可直接编辑的原生 `.pptx` 与配套讲稿。Agent 只负责提炼结论和编写声明式 `deck_spec.json`，不手算像素坐标或拼装底层图形 XML；Python 脚本负责结构检查、图表渲染、`.pptx` 编译及几何溢出检查。

> 将 `<skill_dir>` 替换为本 `SKILL.md` 所在目录的绝对路径。汇报内容与图文表达规范见 [references/narrative-rules.md](references/narrative-rules.md)，JSON 字段与消费脚本见 [references/spec-schema.md](references/spec-schema.md)。

---

## 工作流程

### 步骤 1 · 拟定大纲并请用户确认

读取实验结果或原始材料后，先输出一页汇报大纲，交由用户确认。用户确认前不生成 `deck_spec.json` 或 `.pptx`。大纲遵循 [references/narrative-rules.md](references/narrative-rules.md)，需写明三项内容：

1. 每页的标题判断、主要论点以及拟采用的图或表形式；
2. 需要从文中拿掉的零散排障过程或尚未完成的结果；
3. 内部代号到听众通用表述的映射关系（后续写入 `meta.glossary`）。

---

### 步骤 2 · 校验 `deck_spec.json` 结构（`scripts/lint_spec.py`）

按照 [references/spec-schema.md](references/spec-schema.md) 写出 `deck_spec.json` 后，执行结构校验：

```bash
python3 "<skill_dir>/scripts/lint_spec.py" "<work_dir>/deck_spec.json"
```

脚本检查必填字段、各版式的组件数量范围、配色值、表格列数齐整性、图表字段完整性以及相邻内容页版式是否重复，不设硬编码字数上限或词汇过滤表。

---

### 步骤 3 · 编译 `.pptx` 与同源讲稿（`build_pptx.py` + `verify_pptx.py`）

若用户提供了参考 `.pptx` 母版，先探查画布尺寸、各角色页索引与主字体，再执行编译和文件检查：

```bash
python3 "<skill_dir>/scripts/inspect_template.py" "<template.pptx>"

python3 "<skill_dir>/scripts/build_pptx.py" "<work_dir>/deck_spec.json" \
  -o "<out_dir>/deck.pptx" \
  [--template "<template.pptx>"] \
  [--notes-out "<out_dir>/讲稿.md"]

python3 "<skill_dir>/scripts/verify_pptx.py" "<out_dir>/deck.pptx" --spec "<work_dir>/deck_spec.json"
```

编译器将声明式图表渲染为高分辨率 PNG 嵌入幻灯片，生成可编辑原生表格并统一中西文字体声明，同时输出与幻灯片数字、术语一致的 Markdown 讲稿。

---

### 步骤 4 · 渲染预览与溢出检查（`render_preview.py`）

按播放顺序直接读取 `.pptx` 渲染逐页 PNG 与总览图 `contact_sheet.png`，并按实际字号与字宽检测每个文本框、表格单元格和单行标题是否超出边框：

```bash
python3 "<skill_dir>/scripts/render_preview.py" "<out_dir>/deck.pptx" -o "<work_dir>/preview"
```

存在任何溢出时脚本以非零退出码返回；此时应精简次要条目、调整 `col_weights` 或将背景补充移入 `notes` 讲稿，不得靠生造简称凑宽度。

---

### 步骤 5 · 观众视角独立复核（`extract_audience_view.py` + 只读子 Agent）

制作者往往因熟悉背景而忽略投影画面本身是否交代清楚。交付前导出不含演讲备注的纯画面视图（连续汇报时用 `--prev-pptx` 附带上期结尾与计划页）：

```bash
python3 "<skill_dir>/scripts/extract_audience_view.py" "<out_dir>/deck.pptx" \
  -o "<work_dir>/audience_view.md" \
  [--prev-pptx "<prev_meeting.pptx>"]
```

随后启动一个**不读取代码仓库、原始材料与讲稿**的独立只读子 Agent，仅根据逐页 `slide_*.png` 与 `audience_view.md` 模拟目标听众审阅以下五项：

1. **数字与对比基准**：所有占比和数量是否写清了对应范围与对比基准，前后数据能否互相印证；
2. **术语自明性**：是否存在脱离项目内部语境就容易混淆或产生歧义的词；
3. **图文配合**：文本中大段罗列的数据或代码变化是否更适合改为图或表，图表旁文字是否做到因果解释而不重复图表内容；
4. **卡片与代码整洁度**：是否存在重复标题的冗余小字，或在代码片段中夹带汇报者自拟的解释注释；
5. **跨期一致性**：回应上期问题或延续计划时，口径与上期原件是否一致。

复核中发现核心概念缺失，直接在画面短语中补明；次要背景解释统一放入 `notes` 或 `qa`，不往正文塞入复杂长句。修改后重跑步骤 2–4 确认零溢出再交付。
