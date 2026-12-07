# Dremig PPTX Skill (`dremig-pptx`)

**面向硬核工程、学术研究与技术汇报的反黑话、高留白、真原生可编辑 `.pptx` Agent Skill。**

不再让大模型在 1280×720 画布上盲算像素坐标、堆满套娃圆角框和仓库黑话；大模型只负责提炼结论与填写声明式 JSON，由确定性 Python 引擎执行四重门禁并直接输出可自由编辑的原生 OOXML 演示文稿与同步讲稿。

![Before vs After Comparison](examples/showcase/before_after.png)

---

## 一键安装

### 通用生态（Claude Code / Cursor / Codex / Antigravity）
```bash
npx skills add Dremig/Dremig-pptx-skill
```

### Claude Code 插件市场
```text
/plugin marketplace add Dremig/Dremig-pptx-skill
```

### 本地软链开发安装（多端同步）
```bash
git clone https://github.com/Dremig/Dremig-pptx-skill.git
cd Dremig-pptx-skill
pip install -e ".[dev]"
bash scripts/install_skill.sh
```

---

## 为什么需要这套 Skill？

| 常见 AI 做 PPT 的通病 | `dremig-pptx` 的确定性解法 |
|---|---|
| 满屏仓库代号（`Stage 03`、`R1-R3`、`*.py`、OOM 日志） | **Gate 1 + Gate 2**：对话噪音隔离、受众词典强制映射、黑话与 AI 喜报腔硬拦截 |
| 千篇一律“套娃卡片墙”，每页挤 600+ 字 | **布局引擎 + 密度门禁**：7 种高留白学术/工程版式轮换，相邻两页禁重复，字数 `<= 240/320` |
| 表格拆成几百个散装矩形、文件膨胀到 60 MB、中文掉字 | **Gate 3 OOXML 引擎**：真 `<a:tbl>` 原生表格、`<a:latin>/<a:ea>` 同字族锁定、超重 `.fntdata` 自动瘦身 |
| 盲信文字不看排版效果 | **Gate 4 视觉与留白门禁**：直读 `.pptx` XML 渲染缩略图网格并测算内容区留白率（`>= 42%`） |

---

## 四重门禁工作流

| 阶段 | 执行方 | 核心产出与门禁标准 |
|---|---|---|
| **Gate 1 · 大纲锁词** | Agent + 用户 | 输出 `术语翻译表 + Action Title + 拟用版式`，**必须等用户确认才继续** |
| **Gate 2 · 静态审计** | `scripts/lint_spec.py` | 校验字数上限、相邻版式防重、代码 `<= 8` 行、零黑话/零 AI 宣传词 |
| **Gate 3 · 原生编译** | `scripts/build_pptx.py` + `verify_pptx.py` | 生成 `.pptx`（可选 `--template` 继承母版）与同源 `讲稿.md`，验 ZIP/关系/真表格/字体 |
| **Gate 4 · 视觉与留白** | `scripts/render_preview.py` | 输出每页 PNG 与 `contact_sheet.png`，校验留白率 `>= 42%` 后人工目检 |

---

## CLI 快速验证

```bash
# 1. 静态内容与黑话审计
python3 scripts/lint_spec.py examples/sample_spec.json

# 2. 编译生成原生 PPTX 与讲稿（支持 --template <ref.pptx> 继承已有母版）
python3 scripts/build_pptx.py examples/sample_spec.json \
  -o _build/demo.pptx \
  --theme academic-blue \
  --notes-out _build/notes.md

# 3. 包结构、真表格与字体一致性校验
python3 scripts/verify_pptx.py _build/demo.pptx --spec examples/sample_spec.json

# 4. 渲染缩略图总览与留白率检测
python3 scripts/render_preview.py _build/demo.pptx -o _build/preview
```

<details>
<summary>点击查看样例 10 页全套缩略图总览（contact_sheet.png）</summary>

![10-Slide Contact Sheet](examples/showcase/contact_sheet.png)

</details>

---

## 仓库目录

- [`SKILL.md`](SKILL.md)：Agent 激活入口与四重门禁执行铁律
- [`references/`](references/narrative-rules.md)：[说人话叙事规范](references/narrative-rules.md) 与 [声明式 JSON Schema](references/spec-schema.md)
- [`scripts/`](scripts/lint_spec.py)：`lint_spec.py` · `inspect_template.py` · `build_pptx.py` · `verify_pptx.py` · `render_preview.py` · `install_skill.sh`
- [`tests/`](tests/test_pipeline.py)：覆盖所有门禁规则与模板克隆保真的行为测试（`pytest -q`）
