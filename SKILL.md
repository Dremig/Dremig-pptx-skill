---
name: dremig-pptx
description: >-
  Generates clean, audience-readable, genuinely editable native PowerPoint (.pptx)
  and speaker scripts using strict multi-subagent separation of concerns (content outline,
  visual layout architecture, copywriting, DeckBuilder OOXML assembly with LibreOffice
  verification, and zero-context blind audience review). Use whenever the user asks to
  create, revise, or template a PPT, PPTX, slide deck, research group update, or review.
---

# Dremig PPTX Skill

按“**主线内容 → 样式划分 → 文稿撰写 → 代码填入与真实渲染校验 → 观众盲审**”五步分工流水线，将工程与科研材料制作成结构清晰、视觉饱满且可直接编辑的原生 `.pptx` 与同源讲稿。内容策划、版式几何、文字表达、OOXML 编码填入与外部听众复核分别由独立子 Agent 承担，避免同一角色同时兼顾结构、数字与排版时顾此失彼。

> 将 `<skill_dir>` 替换为本 `SKILL.md` 所在目录的绝对路径。叙事与图文规范见 [references/narrative-rules.md](references/narrative-rules.md)，组件与行内富文本接口见 [references/component-api.md](references/component-api.md)，完整排版示范见 [examples/build_sample_deck.py](examples/build_sample_deck.py)。

---

## 分工流水线与产物契约

| 阶段与产物 | 执行角色 | 输入边界 | 职责与交付要求 |
|---|---|---|---|
| **1. 主线大纲** `<work_dir>/content_plan.md` | 主控 Agent（协调者） | 原始实验数据、代码事实、上期汇报（如有） | 梳理汇报主线，写定每页核心事实、保留/剔除边界与内部术语对照表，提交用户确认大纲 |
| **2. 样式划分** `<work_dir>/style_plan.md` | 样式划分 Subagent | `content_plan.md`、母版信息（`inspect_template.py`）、`component-api.md` | 为每页选择最匹配的视觉结构（泳道反馈图、实心帽头嵌套卡、原生表格、`code_diff`/`bar_compare` 图）、规划精确坐标与各槽位行数 |
| **3. 文稿撰写** `<work_dir>/copy_deck.md` | 文稿撰写 Subagent | `content_plan.md`、`style_plan.md`、`narrative-rules.md` | 按槽位写出单行标题、顶栏判断、行内高亮短句（`**深蓝**` / `!!深红!!`）、图表因果解释及同源 `notes` / `glossary` / `qa` |
| **4. 填入与验收** `.pptx` / `讲稿.md` / `preview/` / `audience_view.md` | 代码填入与校验 Subagent | `style_plan.md`、`copy_deck.md`、母版 `.pptx`（可选） | 调用 `DeckBuilder` 与 `SlideCanvas` 忠实填入并运行 `verify_pptx.py` 与 `render_preview.py`，目检每页 PNG 至零溢出、零误重叠、零空框 |
| **5. 观众盲审** 审核意见清单 | 只读盲审 Subagent | **只读** `audience_view.md` 与 `preview/slide_*.png`（不读原仓与讲稿） | 模拟外部听众核对数字对比基准、术语清晰度、图文因果与跨期一致性；缺口交回步骤 3/4 修正并复验 |

---

## 各阶段操作细节

### 步骤 1 · 确定汇报主线与用户确认（`content_plan.md`）

读取材料后输出一页主线大纲请用户确认，确认前不启动下游制作。`content_plan.md` 写明三项内容：
1. 每页需传达的核心判断、关键数据与拟采用的图表形式；
2. 确定剔除的排障过程或暂不进正文结论的过渡指标；
3. 内部标识到通用领域表述的对照清单（供下游写入 `glossary`）。

---

### 步骤 2 · 样式划分（委托样式 Subagent -> `style_plan.md`）

若使用参考 `.pptx` 母版，先运行 `inspect_template.py` 取得画布尺寸、右上角 Logo 左边界与主字体：

```bash
python3 "<skill_dir>/scripts/inspect_template.py" "<template.pptx>"
```

向样式 Subagent 下发 `content_plan.md`、`component-api.md` 与母版信息，产出 `style_plan.md`：
- 相邻内容页不重复相同版式，根据逻辑选定 `swimlane` + `orth_arrow` + `feedback_loop` 二维框图、`header_card` + `stacked_steps` 紧致嵌套卡、`kpi_strip`、`chevron_bar`、原生 `table` 或 `2x` 高清 `figure`；
- 在正文区域内精确分配各元素 `(x, y, w, h)` 与文本行数容量，维持 `60%–75%` 框体内容填充度，避免大框下半截留白。

---

### 步骤 3 · 撰写页面文案与同源讲稿（委托文稿 Subagent -> `copy_deck.md`）

向文稿 Subagent 下发 `content_plan.md`、`style_plan.md` 与 [references/narrative-rules.md](references/narrative-rules.md)，写出 `copy_deck.md`：
- **严格贴合槽位与听众视角**：每页标题单行容纳且不触及母版右上角 Logo；正文短句只讲一层意思；关键机制标 `**...**`、核心数字标 `!!...!!`；
- **图表与文字互补**：图或表呈现数值与代码对比，旁侧卡片用因果判断解释数字成因，不重复标签；`code_diff` 只放纯正统一 diff，不在代码图内添加汇报标签、脚注或 `//` 解释注释；
- **主副分流**：背景补充、采样口径与追问预案全部写入对应页 `notes` 或 `qa`，不塞入投影画面。

---

### 步骤 4 · 代码填入与确定性验收（委托填入 Subagent -> `.pptx`、`讲稿.md`、`preview/`）

填入 Subagent 严格依据 `style_plan.md` 与 `copy_deck.md` 编写构建脚本（呼叫 `DeckBuilder` 与 `SlideCanvas`，不擅自改写已审定的文稿含义），随后依次执行三项验收脚本：

```bash
python3 "<work_dir>/build_deck.py"

python3 "<skill_dir>/scripts/verify_pptx.py" "<out_dir>/deck.pptx" \
  --expect-slides <N> --min-tables <T> --min-pictures <P> --expected-font "<字体名>"

python3 "<skill_dir>/scripts/render_preview.py" "<out_dir>/deck.pptx" \
  -o "<work_dir>/preview" --engine auto

python3 "<skill_dir>/scripts/extract_audience_view.py" "<out_dir>/deck.pptx" \
  -o "<work_dir>/audience_view.md" [--prev-pptx "<prev_meeting.pptx>"]
```

若 `render_preview.py` 检出任何 `overflows`、`overlaps`、`underfilled`，或人工查看 `preview/slide_*.png` 发现字体、箭头或对齐瑕疵，应立即微调框体坐标或字号，重跑构建与验收脚本直到全部通过。

---

### 步骤 5 · 零背景观众盲审与闭环收尾（委托盲审 Subagent）

启动独立只读子 Agent，明确禁止其访问原始代码仓库、`content_plan.md`、`style_plan.md`、`copy_deck.md` 与讲稿 `.md`，仅输入 `audience_view.md`（若附 `--prev-pptx` 则含上期结尾对照）及逐页 `preview/slide_*.png`。若盲审指出数字基准不清、术语存在歧义或图文脱节，由主控协调文稿与填入 Subagent 定点修改并重跑步骤 4 验收。
