# Dremig PPTX Skill (`dremig-pptx`)

面向工程与科研汇报的多 Subagent 分工 `.pptx` 生成技能（兼容 Claude Code、Codex、Cursor 与 Antigravity）。遵循“主线内容 → 样式划分 → 文稿撰写 → `DeckBuilder` 代码填入与 LibreOffice 真实渲染校验 → 零背景观众盲审”五步隔离流水线，搭配行内富文本高亮、实心帽头嵌套容器、二维泳道与反馈环箭头及原生表格组件库。

![Before vs After Comparison](examples/showcase/before_after.png)

## 快速安装

```bash
npx skills add Dremig/Dremig-pptx-skill
# 或本地开发安装（多端软链同步）：
git clone https://github.com/Dremig/Dremig-pptx-skill.git && bash Dremig-pptx-skill/scripts/install_skill.sh
```

## 导航

| 路径 | 职责 | 入口 |
|---|---|---|
| [`SKILL.md`](SKILL.md) | 多 Subagent 分工规范：内容策划、样式划分、写稿、填入与盲审流程 | [SKILL.md](SKILL.md) |
| [`references/`](references/narrative-rules.md) | 叙事与视觉设计规范；`DeckBuilder` / `SlideCanvas` 与行内标记契约 | [narrative-rules.md](references/narrative-rules.md) · [component-api.md](references/component-api.md) |
| [`examples/`](examples/build_sample_deck.py) | 10 页分布式存储延迟治理完整样例（含二维泳道反馈图与源码差异图） | [build_sample_deck.py](examples/build_sample_deck.py) · [contact_sheet.png](examples/showcase/contact_sheet.png) |
| [`scripts/`](scripts/deck_builder.py) | `DeckBuilder`、原生组件库、图表渲染、包校验、LibreOffice 预览与视角导出 | [deck_builder.py](scripts/deck_builder.py) · [render_preview.py](scripts/render_preview.py) |
| [`tests/`](tests/test_pipeline.py) | 富文本解析、真实中文渲染、溢出/重叠/空框检测、母版继承与视角导出测试 | [test_pipeline.py](tests/test_pipeline.py) |
