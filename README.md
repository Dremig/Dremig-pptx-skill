# Dremig PPTX Skill (`dremig-pptx`)

面向工程与科研汇报的 `.pptx` 生成技能（兼容 Claude Code、Codex、Cursor 与 Antigravity）。Agent 负责提炼结论与输出声明式 `deck_spec.json`；Python 脚本执行结构校验、高分辨率图表渲染、原生 `.pptx` 编译、文本框溢出检查与同源讲稿生成，并配合独立观众视角复核消除汇报盲区。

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
| [`SKILL.md`](SKILL.md) | Agent 工作入口：五步生成与校验流程及命令行用法 | [SKILL.md](SKILL.md) |
| [`references/`](references/narrative-rules.md) | 叙事与图文配合规范；`deck_spec.json` 四列表字段契约 | [narrative-rules.md](references/narrative-rules.md) · [spec-schema.md](references/spec-schema.md) |
| [`examples/`](examples/sample_spec.json) | 10 页分布式存储样例规格（含代码差异图与对比柱图）及预览图 | [sample_spec.json](examples/sample_spec.json) · [contact_sheet.png](examples/showcase/contact_sheet.png) |
| [`scripts/`](scripts/lint_spec.py) | 校验、制图、编译、验收、预览渲染与观众视角导出脚本 | [lint_spec.py](scripts/lint_spec.py) · [build_pptx.py](scripts/build_pptx.py) |
| [`tests/`](tests/test_pipeline.py) | 结构校验、图表嵌入、溢出检测、视角导出与母版继承测试 | [test_pipeline.py](tests/test_pipeline.py) |
