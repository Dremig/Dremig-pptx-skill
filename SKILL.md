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

# Dremig PPTX Skill（五重门禁原生汇报工作流）

将工程与科研工作转为**外部受众 5 秒看懂、视觉信息密、零溢出、真原生可编辑**的 `.pptx` 与同源讲稿。大模型**不得手算像素或 SVG 坐标**，只负责提炼结论与输出声明式 JSON；确定性 Python 脚本负责结构契约校验、高分辨率代码 diff/柱状图渲染、原生 OOXML 编译与 2D 渲染溢出检验。

> **路径说明**：将 `<skill_dir>` 替换为本 `SKILL.md` 所在目录的绝对路径。叙事与视觉原则见 [references/narrative-rules.md](references/narrative-rules.md)，JSON 字段与消费者契约见 [references/spec-schema.md](references/spec-schema.md)。

---

## 强制五步门禁工作流

### Gate 1 · 信息边界、视觉表达与大纲锁定（Agent + 用户，**必停**）

读取实验产物或原始材料后，**仅输出一页大纲方案供用户确认**，不得提前生成 `.json` 或 `.pptx`：

1. **信息边界裁剪**：调试排障流水账与未完成中间态默认不进入正文；只引用已完成且附带完整分母的数据，同套题集分母贯穿前后。
2. **能图不字 · 单句单意 · 零冗余注释**：
   - 案例改动对比优先声明 `figure`（`code_diff` 渲染文件路径、行号槽、红绿增删色带与跨函数行数折叠条；`bar_compare` 渲染定量横向对比图），**绝不往代码框塞作者解释性 `//` 注释或干瘪纯文本框**。
   - **单句只讲一层意思，图文明确分工**：正文中每句话必须一口气顺畅读完，**严禁用分号（`；`）或长括号往同一句硬塞多层背景台账、抽样细节与结论**；上方图表已有具体数字时，下方文字只写因果判断，不重抄分子分母。
   - KPI 指标卡默认 `value + label` 两行即可自明，不写同义重复的第三行说明；内部代号映射进 `meta.glossary`，正文一律使用受众所在领域的清晰自然汉语，**严禁自造电报式缩略词或与受众领域撞车的双关行话**。
3. **明确暂停**：**仅当用户确认大纲后，才可进入 Gate 2–5。**

---

### Gate 2 · 确定性结构契约校验（`scripts/lint_spec.py`）

```bash
python3 "<skill_dir>/scripts/lint_spec.py" "<work_dir>/deck_spec.json"
```

校验必填字段、版式槽位基数、`tone` 枚举、原生 `<a:tbl>` 矩形齐整性、`figure`（`code_diff`/`bar_compare`/`image`）声明完整性及相邻内容页版式防重（不设硬编码字数上限或词表过滤）。

---

### Gate 3 · 高清制图与原生 OOXML 编译（`build_pptx.py` + `verify_pptx.py`）

```bash
python3 "<skill_dir>/scripts/inspect_template.py" "<template.pptx>"  # 可选：探查参考母版
python3 "<skill_dir>/scripts/build_pptx.py" "<work_dir>/deck_spec.json" \
  -o "<out_dir>/deck.pptx" \
  [--template "<template.pptx>"] \
  [--notes-out "<out_dir>/讲稿.md"]

python3 "<skill_dir>/scripts/verify_pptx.py" "<out_dir>/deck.pptx" --spec "<work_dir>/deck_spec.json"
```

将声明式 `figure` 渲染为 `2x` 高分辨率 PNG 嵌入原生 `<p:pic>`，同时生成真 `<a:tbl>` 表格、同字族 `<a:latin>/<a:ea>/<a:cs>` 绑定及严格同源讲稿。

---

### Gate 4 · 缩略图渲染与 2D 几何溢出校验（`render_preview.py`）

```bash
python3 "<skill_dir>/scripts/render_preview.py" "<out_dir>/deck.pptx" -o "<work_dir>/preview"
```

按 `<p:sldIdLst>` 播放顺序渲染逐页 PNG 与 `contact_sheet.png`，按实际字号与渲染字宽检测每个文本框、单元格与不折行标题是否越界溢出（存在溢出即非零退出）。

---

### Gate 5 · 零上下文盲听观众视角审片（`extract_audience_view.py` + 隔离审片子 Agent）

**作者往往受困于“知识的诅咒”而误以为幻灯片自明**。交付前必须剥离全部作者背景生成纯投影视图：

```bash
python3 "<skill_dir>/scripts/extract_audience_view.py" "<out_dir>/deck.pptx" \
  -o "<work_dir>/audience_view.md" \
  [--prev-pptx "<prev_meeting.pptx>"]
```

随后**拉起独立的零上下文子 Agent（禁止读取任何源码、`deck_spec.json` 或 `讲稿.md`）**，仅凭 `preview/slide_*.png`、`audience_view.md`（及目标受众画像与上期对比页）独立挑刺，核查五项并修完复检后再交付：
1. **无解释数字与突兀分母**：是否存在未定义分母、混用两套样本总数或缺具体对比基准的占比；
2. **领域歧义词与行话**：在目标受众语境中是否易误解（如代号、`给报错` 等模糊短语或内部简称）；
3. **冗余小字注释与代码注水**：是否有同义重复的卡片小字、代码里的解释性注释；
4. **可视觉化纯文字**：大段代码或数字比较是否应改用 `code_diff` / `bar_compare` 图像；
5. **跨期口径连续性**：回应上期问题或计划表时，表述与数字是否与上期实物一致。

> **Gate 5 修订分流红线**：盲审指出的核心概念缺失（如未交代评测模型或输入条件）用几个字在标题或标签点明；次要台账解释（如某次抽测子样本数量、少数报错案例明细、历史判分口径微调）**一律写入 `notes` 讲稿或 `qa`，不得为回应细枝末节而把幻灯片正文改成分号/括号长难句**。
