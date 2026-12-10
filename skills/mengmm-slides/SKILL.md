---
name: mengmm-slides
description: >-
  Organize, design, and build presentation slide decks in Typst, LaTeX Beamer,
  or editable PowerPoint (.pptx) using the Mengmm template suite, with
  palette-synced charts, PDF figure cropping, speaker notes, and visual QA.
  Use when creating slides, PPTs, Beamer/Typst presentations, paper talks,
  thesis defenses, architecture reviews, business reports, product pitches,
  or courseware from papers, docs, codebases, or rough outlines.
---

# Mengmm Slides — 全场景幻灯片组织与三端生成

将论文、技术文档、业务数据或提纲组织为视觉统一的 **Mengmm** 演示文稿，驱动 **Typst**、**LaTeX Beamer** 或 **PowerPoint (.pptx)** 产出成品，并配套数据图表、原图裁切、逐页讲稿与渲染质检。

**核心原则：版式交给模板与脚本，叙事与内容交给模型；上页数字必须有据可查，渲染验收通过才交付。**

## 1. 开工前快速确认（缺省即用默认值）

若用户已说明需求则直接开工；未说明时最多确认以下 4 项（或直接采用括号内默认值并在交付时写明）：

| 项目 | 选项 | 默认值 |
| :--- | :--- | :--- |
| 输出格式 | `typst`（编译快、可现场渲染验图）/ `pptx`（方便多人拖放编辑）/ `latex`（Overleaf XeLaTeX） | `typst`（需交付给非技术同事编辑时选 `pptx`） |
| 演示场景与时长 | 学术汇报 / 技术评审 / 业务总结 / 产品路演 / 教学课件；汇报分钟数 | 按输入材料自动推断，默认 `10–15` 分钟 |
| 主题色与画幅 | 7 色系（`blue`/`red`/`purple`/`black`/`brown`/`green`/`teal`）× 3 深度（`light`/`standard`/`deep`）或自定义 Hex；`16-9` / `4-3` | `blue` / `standard`，`16-9` |
| 学校 / 组织 Logo | 可选路径（仓库 `assets/logos/` 已内置 PKU 校徽示例）+ 封面/正文位置 | 不放（留空完全隐藏） |

## 2. 六步标准工作流

```text
Task Progress:
- [ ] Step 1: 识别场景并抽取结构化素材（必要时建立数据账本 numbers.md）
- [ ] Step 2: 规划叙事大纲、页数节奏与每页版式原型
- [ ] Step 3: 准备视觉素材（PDF 原图裁切 / 配色同步图表生成）
- [ ] Step 4: 生成目标格式源码或 JSON 并构建输出文件
- [ ] Step 5: 生成逐页演讲备注（speaker_notes.md 或 PPTX 原生备注）
- [ ] Step 6: 渲染预览图逐页自检（溢出 / 遮挡 / 数据核对），清零问题后交付
```

### Step 1 & Step 2：场景叙事与版式规划
- 根据场景按需查阅 [references/scenarios.md](references/scenarios.md)，选取对应叙事骨架与检查重点（学术论文、技术架构、业务总结、产品 Pitch、教学课件）。
- 按需查阅 [references/layout-and-qa.md](references/layout-and-qa.md) 控制每页字数预算、时间配比（`1~1.5 min/页`）与版式轮换（避免连续 3 页以上纯列表）。
- **防幻觉红线**：任何实验数据、业务 KPI、性能压测值必须来自用户输入或代码计算，不得编造；如源材料含大量数字，先建 `numbers.md` 核对表再上页。

### Step 3：视觉素材制作（优先执行配套脚本）

1. **生成与 Mengmm 主题色同步的数据图表**（矢量 `.pdf` + 300 DPI `.png`，主色高亮重点、灰阶压低基线）：
   ```bash
   uv run --with matplotlib --with pillow python3 skills/mengmm-slides/scripts/theme_chart.py \
     --spec chart.json --theme blue --depth standard --out-prefix out/charts/perf
   ```
   支持 `type`: `bar` | `horizontal_bar` | `grouped_bar` | `line`。
2. **从论文/报告 PDF 高清裁取原图并自动去白边**：
   ```bash
   uv run --with pypdfium2 --with pillow python3 skills/mengmm-slides/scripts/crop_pdf_figure.py \
     --pdf source.pdf --page 3 --bbox 0.05,0.10,0.95,0.52 --dpi 300 --output out/figures/fig1.png
   ```
   不传 `--bbox` 时自动裁去整页白边；传归一化 `x0,y0,x1,y1`（0~1）精确定位图/表区域。

### Step 4：三端构建方式

- **Typst（`typst/`）**：基于 `typst/mengmm.typ` 编写 `.typ` 文件，使用 `#title-slide()`、`#outline-slide()`、`#section()`/`#subsection()`/`#slide(title: ...)`、`#block-box()`、`#example-block()`、`#cols()`、`#thanks-slide()`，然后编译：
  ```bash
  typst compile --root . path/to/deck.typ out/deck.pdf
  ```
- **PowerPoint（`pptx/`）**：撰写结构化 `deck.json`（含 `sections`、`slides` 及每页 `layout`: `bullets` / `two_column` / `table` / `figure` / `code` 与 `notes` 演讲备注），由版式引擎一键生成：
  ```bash
  uv run --with python-pptx --with pillow python3 pptx/generate_mengmm.py \
    --title "标题" --subtitle "副标题" --author "作者" --institute "机构" \
    --theme blue --depth standard --aspect-ratio 16-9 \
    --slides-json out/deck.json --output out/deck.pptx
  ```
- **LaTeX Beamer（`latex/`）**：基于 `latex/Mengmm.sty` 与 `latex/new.tex` 编写 `.tex`，配置 `\usepackage[theme=..., depth=...]{Mengmm}` 与 `\mengmmsetup{...}`，用 `\mengmmtitleframe` 与 `\mengmmthanksframe` 包裹首尾页（Overleaf 编译器选 **XeLaTeX**）。

### Step 5：演讲稿与时间配比
- PPTX 模式直接将每页讲稿写入 `deck.json` 的 `notes` 字段（注入原生 PowerPoint 演讲者备注）。
- Typst / LaTeX 模式同步生成 `speaker_notes.md`，按页标注核心口播要点与预估用时（总时长留出 10% 缓冲）。

### Step 6：渲染视觉自检（强制闭环）
对生成的 PDF 运行拼图预览脚本，用图像查看能力逐页检查：
```bash
uv run --with pypdfium2 --with pillow python3 skills/mengmm-slides/scripts/render_preview.py \
  --pdf out/deck.pdf --out-dir /tmp/mengmm_qa
```
检查 `/tmp/mengmm_qa/contact_sheet.png` 及关键单页：确认无文字溢出、无元素遮挡、图表清晰、Logo 与底色对比自然、页码连续。发现问题必须修复并重新渲染确认后再交付。

## 3. 配色与 Logo 快速参考

- **7 色系 × 3 深度**：`blue` / `red` / `purple` / `black` / `brown` / `green` / `teal` × `light` / `standard` / `deep`，或自定义 `custom-color`（`#RRGGBB`）。
- **封面 Logo 位置**：`bottom-center`（默认）| `top-center` | `top-left` | `top-right` | `bottom-left` | `bottom-right` | `none`。
- **正文 Logo 位置**：`header-right`（默认，可配反白 `header-logo`）| `top-right` | `bottom-right` | `bottom-left` | `watermark` | `none`。

## 扩展阅读
- 5 大场景叙事模板与材料拆解指南：[references/scenarios.md](references/scenarios.md)
- 版式密度预算、图表配色规范与视觉自检清单：[references/layout-and-qa.md](references/layout-and-qa.md)
