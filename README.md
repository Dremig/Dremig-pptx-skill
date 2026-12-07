# Dremig PPTX Skill (`dremig-pptx`)

面向工程与学术汇报的声明式原生 `.pptx` Agent Skill（兼容 Claude Code、Codex、Cursor 与 Antigravity）。大模型只提炼结论并填写声明式 `deck_spec.json`；确定性 Python 引擎执行大纲确认、结构校验、`2x` 代码 diff/比例对比图渲染、原生 `<a:tbl>` OOXML 编译、2D 溢出检测及零上下文盲听观众视角审片，同步生成同源讲稿。

![Before vs After Comparison](examples/showcase/before_after.png)

## 快速安装

```bash
npx skills add Dremig/Dremig-pptx-skill
# 或本地开发安装（多端软链同步）：
git clone https://github.com/Dremig/Dremig-pptx-skill.git && bash Dremig-pptx-skill/scripts/install_skill.sh
```

## 导航

| 路径 | 内容 | 入口 |
|---|---|---|
| [`SKILL.md`](SKILL.md) | Agent 激活入口：Gate 1–5 五重门禁工作流与 CLI 契约 | [SKILL.md](SKILL.md) |
| [`references/`](references/narrative-rules.md) | 视觉优先与盲审规范；四列表消费者 Schema 定义 | [narrative-rules.md](references/narrative-rules.md) · [spec-schema.md](references/spec-schema.md) |
| [`examples/`](examples/sample_spec.json) | 10 页分布式存储教学样例（含代码 diff 与比例图）与缩略图 | [sample_spec.json](examples/sample_spec.json) · [contact_sheet.png](examples/showcase/contact_sheet.png) |
| [`scripts/`](scripts/lint_spec.py) | `lint_spec.py` · `render_figures.py` · `build_pptx.py` · `verify_pptx.py` · `render_preview.py` · `extract_audience_view.py` | [lint_spec.py](scripts/lint_spec.py) · [render_figures.py](scripts/render_figures.py) |
| [`tests/`](tests/test_pipeline.py) | 结构契约、高清图嵌入、2D 溢出、盲审视图与母版行为测试 | [test_pipeline.py](tests/test_pipeline.py) |
