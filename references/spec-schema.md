# `deck_spec.json` 声明式规格与消费者契约

`scripts/lint_spec.py`、`scripts/build_pptx.py`、`scripts/render_figures.py`、`scripts/verify_pptx.py` 与 `scripts/render_preview.py` 消费同一份 `deck_spec.json`。大模型不生成像素坐标、EMU 单位或 XML 字符串；下列每张 Schema 表按 **Dremig-QuickStart 四列契约**定义字段及真实下游消费者，无消费者的字段不落盘。内容是否超出边框由 Gate 4 渲染器按实际 2D 边框检测，**无固定字数阈值**。

---

## 1. 顶层与元信息字段

| 字段路径 | 类型与取值 | 意义 | 消费者 |
|---|---|---|---|
| `meta.title` | `str`（必填，非空） | 演示文稿主标题 | `lint_spec.py` · `layouts.py::render_cover` · `build_pptx.py::build_speaker_notes_md` |
| `meta.short_title` | `str`（必填，非空） | 页脚与讲稿标题简称 | `lint_spec.py` · `layouts.py::render_standalone_chrome` · `build_pptx.py` |
| `meta.subtitle` | `str`（可选） | 封面默认副标题 | `layouts.py::render_cover` · `build_pptx.py::_populate_template_cover` |
| `meta.author` | `str`（可选） | 封面默认汇报团队或作者 | `layouts.py::render_cover` · `build_pptx.py::_populate_template_cover` |
| `meta.date` | `str`（可选） | 封面日期标识 | `layouts.py::render_cover` · `build_pptx.py::_populate_template_cover` |
| `meta.glossary` | `dict[str, str]`（可选） | `内部标识 -> 汇报统一表述` | `lint_spec.py` · `build_pptx.py::build_speaker_notes_md`（生成讲稿术语对照表） |
| `slides[]` | `list[dict]`（必填，非空） | 按播放顺序列出的幻灯片规格 | `lint_spec.py` · `build_pptx.py::build_deck` · `verify_pptx.py` |
| `qa[]` | `list[{question, answer}]`（可选） | 备用答辩问答清单 | `lint_spec.py` · `build_pptx.py::build_speaker_notes_md` |
| `sources[]` | `list[str]`（可选） | 数字与实验出处清单 | `lint_spec.py` · `build_pptx.py::build_speaker_notes_md` |

允许的 `tone` / `tag_tone` 枚举值：`blue`、`navy`、`green`、`amber`、`slate`（由 `ooxml_helpers.ThemePalette.tone` 映射至克制配色，`lint_spec.py` 强制校验）。

---

## 2. 声明式高分辨率图像对象（`FigureObject`）

可用于 `case_walkthrough` 的 `left.figure` / `right.figure` 以及 `column_attribution` 的 `columns[].figure`：

| `kind` 取值 | 必填与可选字段 | 意义 | 消费者 |
|---|---|---|---|
| `"code_diff"` | `file`, `tag?`, `tag_tone?`, `hunks[{header?, gap?, lines[{no?, op?, code}]}]`（`1..4` 段，`op` 为 `" "` / `"+"` / `"-"` / `"!"`） | 渲染带文件路径头、行号槽、增删 highlight 色带与跨函数折叠提示的高清 diff 图 | `lint_spec.py::_check_figure` · `render_figures.py::_render_code_diff` · `verify_pptx.py` |
| `"bar_compare"` | `title?`, `max_value?`, `items[{label, value, display, tone?}]`（`2..5` 项，`value >= 0`） | 渲染横向进度比例对比图 | `lint_spec.py::_check_figure` · `render_figures.py::_render_bar_compare` · `verify_pptx.py` |
| `"image"` | `path`, `caption?`（相对路径以 `spec` 所在目录为基准） | 等比嵌合外部高精度 PNG/截图并加边框与图注 | `lint_spec.py::_check_figure` · `render_figures.py::_render_image_figure` · `verify_pptx.py` |

---

## 3. 十种内置版式与消费者表

### 3.1 结构页：`cover` / `toc` / `closing`

| 字段路径 | 类型与取值 | 意义 | 消费者 |
|---|---|---|---|
| `layout` | `"cover"` / `"toc"` / `"closing"` | 指定结构页原型 | `lint_spec.py` · `build_pptx.py::build_deck` |
| `title` | `str`（必填，非空） | 封面/目录/尾页主标题 | `lint_spec.py` · `layouts.py` · `build_pptx.py` |
| `subtitle` | `str`（`cover`/`closing` 可选） | 副标题说明 | `layouts.py` · `build_pptx.py::_populate_template_cover` |
| `author` / `date` | `str`（`cover` 可选） | 覆盖 `meta` 默认署名与日期 | `layouts.py::render_cover` · `build_pptx.py::_populate_template_cover` |
| `items[]` | `list[str]`（`toc` 必填，`1..8` 项） | 目录条目列表 | `lint_spec.py` · `layouts.py::render_toc` · `build_pptx.py::_populate_template_toc` |
| `notes` | `str`（必填，非空） | 对应页演讲口播文本 | `lint_spec.py` · `build_pptx.py::build_deck`（写入 PPT notes 与 `讲稿.md`） |

### 3.2 `metrics_evolution`（顶部两行 KPI + 左下原生表 + 右下收敛栏）

| 字段路径 | 类型与取值 | 意义 | 消费者 |
|---|---|---|---|
| `title` / `takeaway` | `str`（`title` 必填，`takeaway` 可选） | 页眉标题与结论横幅 | `lint_spec.py` · `layouts.py::render_metrics_evolution` |
| `kpis[]` | `list[{value, label, detail?, tone?}]`（`1..4` 项，建议省略 `detail` 保持两行清爽） | 顶部指标卡 | `lint_spec.py` · `layouts.py::render_metrics_evolution` |
| `table` | `{title?, headers[], rows[][], col_weights?, highlight_rows?, footnote?}` | 左下原生 `<a:tbl>` 对照表 | `lint_spec.py::_check_table` · `layouts.py` · `verify_pptx.py` |
| `summary` | `{title?, items[1..4]}` | 右下要点卡（字符串或 `{heading, text}`） | `lint_spec.py` · `layouts.py::render_metrics_evolution` |
| `notes` | `str`（必填，非空） | 演讲口播与数字口径补充 | `lint_spec.py` · `build_pptx.py` |

### 3.3 `data_table`（全宽原生表 + 底部结论卡）

| 字段路径 | 类型与取值 | 意义 | 消费者 |
|---|---|---|---|
| `title` / `takeaway` | `str` | 页眉标题与结论横幅 | `lint_spec.py` · `layouts.py::render_data_table` |
| `table` | `{headers[], rows[][], col_weights?, highlight_rows?}` | 全宽原生 `<a:tbl>` 表 | `lint_spec.py::_check_table` · `layouts.py` · `verify_pptx.py` |
| `cards[]` | `list[{title, bullets[], tone?}]`（可选，`0..2` 项） | 表下方并列结论卡 | `lint_spec.py` · `layouts.py::render_data_table` |
| `notes` | `str`（必填，非空） | 演讲口播备注 | `lint_spec.py` · `build_pptx.py` |

### 3.4 `pipeline_flow`（横向流程链 + 底部说明卡）

| 字段路径 | 类型与取值 | 意义 | 消费者 |
|---|---|---|---|
| `steps[]` | `list[{title, subtitle?, tone?}]`（`2..5` 项） | 带序号的横向流程节点 | `lint_spec.py` · `layouts.py::render_pipeline_flow` |
| `feedback_note` | `str`（可选） | 流程下方闭环反馈提示 | `layouts.py::render_pipeline_flow` |
| `cards[]` | `list[{title, body, tone?, dashed?}]`（可选，`0..3` 项） | 底部机制解释卡片 | `lint_spec.py` · `layouts.py::render_pipeline_flow` |

### 3.5 `case_walkthrough`（单/双案例对照图解 + 底部过程条）

| 字段路径 | 类型与取值 | 意义 | 消费者 |
|---|---|---|---|
| `flow_arrow` | `bool`（可选，默认 `false`） | 两栏中间是否绘制演变箭头 | `layouts.py::render_case_walkthrough` |
| `left` / `right` | `{badge?, tone?, bullets?, figure?, code?, callout?}`（同面板不可混用 `figure` 与 `code`） | 左右对比面板（`figure` 渲染为 `<p:pic>`） | `lint_spec.py` · `layouts.py::_render_case_panel` · `render_figures.py` |
| `trace_steps[]` | `list[{title, text}]`（可选，`0..5` 项） | 底部对比结论/演进条 | `lint_spec.py` · `layouts.py::render_case_walkthrough` |

### 3.6 `stage_funnel`（2–5 列阶段递进卡 + 底部横幅）

| 字段路径 | 类型与取值 | 意义 | 消费者 |
|---|---|---|---|
| `stages[]` | `list[{label, metric?, bullets[], tone?}]`（`2..5` 项） | 并列阶段漏斗/保护闸 | `lint_spec.py` · `layouts.py::render_stage_funnel` |
| `footer` | `{title, text}`（可选） | 底部汇总横幅 | `layouts.py::render_stage_funnel` |

### 3.7 `column_attribution`（2–4 列归因分析卡 + 可选图 + 底部胶囊）

| 字段路径 | 类型与取值 | 意义 | 消费者 |
|---|---|---|---|
| `columns[]` | `list[{title, body, figure?, evidence?, pill?, tone?}]`（`2..4` 项） | 归因分析、可选比例对比图与底部胶囊 | `lint_spec.py` · `layouts.py::render_column_attribution` · `render_figures.py` |

### 3.8 `roadmap_checklist`（4 卡阶段计划或双区勾选清单）

| 字段路径 | 类型与取值 | 意义 | 消费者 |
|---|---|---|---|
| `mode` | `"cards"` / `"checklists"`（默认由字段推导） | 切换 4 卡视图或双区清单视图 | `lint_spec.py` · `layouts.py::render_roadmap_checklist` |
| `cards[]` | `list[{title, body, status?, tone?, dashed?}]`（`cards` 模式 `1..4` 项） | 阶段行动卡与状态胶囊 | `lint_spec.py` · `layouts.py::render_roadmap_checklist` |
| `sections[]` | `list[{title, tone?, items[]}]`（`checklists` 模式 `1..2` 项） | 分组勾选列表 | `lint_spec.py` · `layouts.py::render_roadmap_checklist` |
