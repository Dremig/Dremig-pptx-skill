# Dremig PPTX Skill (`dremig-pptx`)

面向工程与学术汇报的声明式原生 `.pptx` Agent Skill（兼容 Claude Code、Codex、Cursor 与 Antigravity）。大模型只负责提炼结论并填写声明式 `deck_spec.json`；确定性 Python 引擎执行大纲确认、结构与密度审计、原生 `<a:tbl>` OOXML 编译（可选母版字体继承与超重 `.fntdata` 瘦身）及内容区留白校验（`>= 42%`），同步生成严格同源的演讲讲稿。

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
| [`SKILL.md`](SKILL.md) | Agent 激活入口：Gate 1–4 门禁工作流与 CLI 执行契约 | [SKILL.md](SKILL.md) |
| [`references/`](references/narrative-rules.md) | 信息边界、术语对齐与动作标题原则；四列表消费者 Schema 规范 | [narrative-rules.md](references/narrative-rules.md) · [spec-schema.md](references/spec-schema.md) |
| [`examples/`](examples/sample_spec.json) | 10 页分布式存储教学样例规格、对比图与全套缩略图 | [sample_spec.json](examples/sample_spec.json) · [contact_sheet.png](examples/showcase/contact_sheet.png) |
| [`scripts/`](scripts/lint_spec.py) | `lint_spec.py` · `inspect_template.py` · `build_pptx.py` · `verify_pptx.py` · `render_preview.py` | [lint_spec.py](scripts/lint_spec.py) · [build_pptx.py](scripts/build_pptx.py) |
| [`tests/`](tests/test_pipeline.py) | 门禁契约、表几何校验、母版克隆与留白率行为测试 | [test_pipeline.py](tests/test_pipeline.py) |
