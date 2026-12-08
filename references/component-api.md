# 组件接口与行内富文本标记

本文件定义 [`scripts/deck_builder.py`](../scripts/deck_builder.py)、[`scripts/ooxml_helpers.py`](../scripts/ooxml_helpers.py) 与 [`scripts/render_figures.py`](../scripts/render_figures.py) 的编程契约与几何边界。画布统一采用 `1280 × 720 px` 逻辑坐标（内部自动转换为 `1 px = 9525 EMU`）。

---

## 1. 幻灯片生命周期接口（`DeckBuilder` / `SlideCanvas`）

| 接口 | 职责 | 核心参数 | 行为与约束 |
|---|---|---|---|
| `DeckBuilder(...)` | 初始化演示文稿并继承母版样式 | `title, subtitle, author, date, short_title, template_path, theme, glossary, base_dir` | 指定 `template_path` 时只读继承主字体与页眉页脚，移除未保留模板页 |
| `add_cover(...)` | 生成封面页 | `title, subtitle, author, date, notes` | 有母版时复用封面角色页并统一中西文字体声明 |
| `add_toc(items, ...)` | 生成目录页 | `items: list[str], title, notes` | 按页序编号 `01..NN`，多余模板槽位自动清除 |
| `add_content_slide(title, ...)` | 新建可自由排版的正文画布 | `title, takeaway, notes` | 克隆母版页眉页脚并将主标题宽度限位在右上角 Logo 左侧；有 `takeaway` 时 `body_top = 152` |
| `add_closing(...)` | 生成结束页 | `title, subtitle, notes` | 默认复写模板末页并写入对应备注 |
| `add_qa` / `add_source` | 登记问答与出处 | `question, answer` / `source` | 与 `glossary` 一同导出至同源 Markdown 讲稿 |
| `save(out_pptx, ...)` | 落盘 `.pptx` 与讲稿 | `out_pptx, notes_out, slim_fonts` | 默认清理 `> 1 MB` 冗余嵌入字体部件并同步生成讲稿 |

---

## 2. 行内富文本标记

所有文本框、表格单元格、结论条与子卡片均可直接传入纯文本字符串、段落字典列表或显式 Run 列表。字符串自动识别三类行内强调标记（浅色底生效，深色填充底自动保持高对比高亮）：

| 标记语法 | 渲染样式 | 适用场景 | 示例 |
|---|---|---|---|
| `**文本**` | 粗体深蓝（`theme.navy` `#0339A6`） | 核心机制、关键策略、结论短语 | `启用 **64 路独立分片桶** 消除全局读锁` |
| `!!文本!!` | 粗体深红（`theme.crimson` `#C00000`） | 核心数值、对比落差、异常指标 | `P99.9 从 !!84.2 ms!! 压降至 !!14.1 ms!!` |
| `` `代码` `` | 等宽字体（`theme.font_mono`） | 函数名、配置表达式、阈值常量 | `限流上限调节至 <= 48 MB/s` |
| `[(text, size, bold, color)]` | 显式逐段控制字号、粗细与颜色 | 需要自定义字号或灰阶分隔符的底栏 | `[("产出汇总", 13.0, True, "0339A6")]` |

---

## 3. 原生排版与架构图组件（`SlideCanvas`）

| 组件方法 | 职责 | 关键参数 | 版面几何约束 |
|---|---|---|---|
| `kpi_strip` | 渲染横排关键指标条 | `x, y, w, h, kpis, gap, val_size, lbl_size` | 推荐高度 `68–82 px`，适合 `2..5` 项“数值 + 指标名称” |
| `header_card` | 生成带实心标题帽的容器框 | `x, y, w, h, title, tone, header_h, crown` | `crown=True` 生成跨顶边框胶囊标题；返回内框坐标 `body_rect` 供嵌套子组件 |
| `stacked_steps` | 在指定区域内等高堆叠子步骤框 | `rect, steps, gap, align, title_size, desc_size` | 将 `rect` 严密平分给各子框，消除大卡片下半截空洞 |
| `swimlane` | 绘制横向泳道区与左上角道标 | `x, y, w, h, title, fill, border` | 返回内侧可用坐标 `(ix, iy, iw, ih)`，用于容纳多节点流程图 |
| `block_arrow` / `orth_arrow` | 绘制实心块箭头与正交连线 | `direction, fill` / `x1, y1, x2, y2, dashed, arrow_end` | `orth_arrow` 严格清除 `flipH`/`flipV` 并显式设置三角形箭头端 |
| `feedback_loop` | 绘制三段式正交反馈回流与居中标签 | `x_from, y_from, x_to, y_to, y_rail, label` | 默认橙棕色虚线沿 `y_rail` 回指前置环节，居中带白底标签 |
| `chevron_bar` | 绘制横向阶段推进箭头条 | `x, y, w, h, items, active_index` | 首项为平左五边形，其余为燕尾形箭头；`active_index="all"` 全部高亮 |
| `table` | 插入原生可编辑 `<a:tbl>` 表格 | `headers, rows, x, y, w, h, col_weights, highlight_rows, highlight_cols` | 全四边浅色网格线，支持列宽权重、整行高亮与关键对比列着色 |
| `figure` | 嵌入 `2x` 高清图片（`code_diff` / `bar_compare` / `image`） | `fig: dict, x, y, w, h` | 保持原始纵横比嵌入；`code_diff` 只渲染纯标准统一 diff（无标签、脚注或作者注释） |
| `bottom_bar` | 绘制页面底部居中指标/结论总栏 | `x, y, w, h, content, size_pt` | 单条或两行以内居中收尾，汇总本页关键数字 |

---

## 4. `figure` 数据结构

- **`code_diff`**：`{"kind": "code_diff", "file": "路径", "hunks": [{"old_start": 起始旧行号, "new_start": 起始新行号, "func": "所属函数名", "lines": [{"op": " |-|+", "code": "原始代码", "focus": False}]}]}`（自动生成标准 `@@ -old,n +new,m @@ func` 块头与双栏新旧行号；`focus: True` 仅用于未改动关键行高亮；禁止传入 `tag`、`tag_tone`、`gap` 或非 `@@` 标题，禁止往代码里塞作者解释）
- **`bar_compare`**：`{"kind": "bar_compare", "title": "图表标题", "max_value": 100, "items": [{"label": "对照项", "value": 数值, "display": "显示标签", "tone": "navy|blue|green|amber|rose|crimson"}]}`
- **`image`**：`{"kind": "image", "path": "相对路径", "caption": "图注", "highlight_boxes": [[x0, y0, x1, y1]]}`（`highlight_boxes` 使用 `0.0..1.0` 归一化坐标绘制红色突出框）
