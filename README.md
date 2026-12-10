# Mengmm 演示模板套件（LaTeX Beamer / Typst / PowerPoint）

由 [**tuna/THU-Beamer-Theme**](https://github.com/tuna/THU-Beamer-Theme) 演进而来，现提供 **LaTeX Beamer**、**Typst（纯原生零依赖）**、**PowerPoint（.pptx）** 三套视觉高度一致、目录彼此独立的演示模板。

## 目录结构

```text
Mengmm-Beamer/
├── latex/           # LaTeX Beamer 模板（可单独上传 Overleaf，编译器选 XeLaTeX）
├── typst/           # 纯原生零外部依赖 Typst 模板（Typst >= 0.12，离线即用）
├── pptx/            # 预生成 16:9 / 4:3 .pptx 模板 + Python 定制生成器（支持 --slides-json）
├── skills/
│   └── mengmm-slides/   # 全场景 AI Agent Skill（学术/技术/业务/路演/教学，含出图、裁图与视觉自检脚本）
├── .cursor/skills/      # Cursor 项目级自动发现软链接 -> skills/mengmm-slides
└── assets/
    └── logos/       # 学校 / 组织 Logo 指南（已内置 PKU 校徽三端示例）
```

各目录均可独立使用，详细说明见各子目录 `README.md`：
- [`latex/README.md`](latex/README.md)（原 Overleaf 预览：[OverLeaf 查看 new](https://cn.overleaf.com/read/kfgjsfmfbjxq#a61413)）
- [`typst/README.md`](typst/README.md)
- [`pptx/README.md`](pptx/README.md)

---

## 核心特性

1. **经典 Mengmm 视觉骨架**：顶部 `smoothbars` 章节小圆点导航栏、深色全宽标题栏、圆形列表与目录编号、双行深色页脚（作者 / 小节 / 机构 + 题目 / 子小节 / 页码）、横幅封面与 `Thanks!` 尾页。
2. **默认 16:9 宽屏，一键切换 4:3**：三端统一支持 `16:9`（默认）与 `4:3`。
3. **7 大色系 × 3 档深度 + 自定义色**：每个主色自动按 `100% / 75% / 50%` 派生结构深浅层次。
4. **多位置可选学校 / 组织 Logo**：不设置路径时完全隐藏零占位；支持单独配置深色标题栏专用反白 Logo。

---

## 主题色与深度档位（三端一致）

| `theme` 色系 | `light`（明快） | `standard`（标准，默认） | `deep`（深沉） |
| :--- | :---: | :---: | :---: |
| `blue`（蓝，默认） | `#2B4C8C` | `#191970` | `#0F144A` |
| `red`（红） | `#B3261E` | `#8C1515` | `#5E0D0D` |
| `purple`（紫） | `#82318E` | `#660874` | `#43054D` |
| `black`（黑） | `#454545` | `#262626` | `#141414` |
| `brown`（棕） | `#7C4D2B` | `#5C3317` | `#3D210E` |
| `green`（绿） | `#2E6F5E` | `#1B4D3E` | `#103227` |
| `teal`（青） | `#1D6F82` | `#0F4C5C` | `#09313C` |

另支持直接传入自定义十六进制主色（`custom-color` / `custom_color`）。

---

## 可选学校 / 组织 Logo 位置

将 Logo 放入 [`assets/logos/`](assets/logos/README.md)（或任意路径）后，可在三端自由组合位置：

- **封面位置 (`cover-logo-pos` / `cover_logo_pos`)**：`bottom-center`（默认）\| `top-center` \| `top-left` \| `top-right` \| `bottom-left` \| `bottom-right` \| `none`
- **正文位置 (`content-logo-pos` / `content_logo_pos`)**：`header-right`（默认）\| `top-right` \| `bottom-right` \| `bottom-left` \| `watermark`（半透明居中水印）\| `none`
- **反白 Logo (`header-logo` / `header_logo`)**：深色标题栏右侧专用，留空时自动复用 `logo`。

---

## 三端快速开始

### 1. LaTeX Beamer（`latex/`）
```latex
\documentclass[aspectratio=169]{beamer} % 去掉选项切换 4:3
\usepackage[theme=red, depth=deep]{Mengmm}
\mengmmsetup{
  logo=../assets/logos/school.png,
  header-logo=../assets/logos/school_white.png,
  cover-logo-pos=top-right,
  content-logo-pos=header-right,
}
```
在 Overleaf 中使用时请将编译器改为 **XeLaTeX**。

### 2. Typst（`typst/`）
```typst
#import "mengmm.typ": *

#show: mengmm-theme.with(
  title: "报告题目",
  author: "作者",
  institute: "某某大学",
  aspect-ratio: "16-9", // 或 "4-3"
  theme: "green",       // 7 色系
  depth: "standard",    // light | standard | deep
  logo: "../assets/logos/school.png",
  cover-logo-pos: "bottom-center",
  content-logo-pos: "watermark",
)
```
```bash
typst compile --root . typst/new.typ typst/new.pdf
```

### 3. PowerPoint（`pptx/`）
- 直接双击打开 [`pptx/mengmm_16x9.pptx`](pptx/mengmm_16x9.pptx) 或 [`pptx/mengmm_4x3.pptx`](pptx/mengmm_4x3.pptx) 即可编辑；
- 或用脚本定制配色、画幅、Logo 及自定义页面 JSON（`--slides-json` 支持 `bullets` / `two_column` / `table` / `figure` / `code` 与原生演讲备注）一键生成：
```bash
uv run --with python-pptx --with pillow python3 pptx/generate_mengmm.py \
  --theme red --depth standard --aspect-ratio 16-9 \
  --logo assets/logos/pku_logo.png \
  --header-logo assets/logos/pku_logo_white.png \
  --cover-logo-pos top-center \
  --content-logo-pos header-right \
  --output custom_slides.pptx
```

---

## 内置 Agent Skill：`mengmm-slides`

本仓库内置全场景演示组织 Skill（[`skills/mengmm-slides/SKILL.md`](skills/mengmm-slides/SKILL.md)），并已通过 `.cursor/skills/mengmm-slides` 配置项目级自动发现，同时也兼容 **Claude Code** / **Codex**（可复制或软链 `skills/mengmm-slides/` 至个人 skills 目录）。

- **覆盖 5 大场景**：学术汇报/答辩、技术架构评审/复盘、业务周报/季度总结、产品发布/Pitch 路演、教学课件/Workshop（见 [`references/scenarios.md`](skills/mengmm-slides/references/scenarios.md)）。
- **配套脚本**：
  - `skills/mengmm-slides/scripts/theme_chart.py`：自动同步 Mengmm 7×3 主题色的矢量 PDF + 300 DPI PNG 数据图生成器（主色高亮重点、灰阶压低基准）。
  - `skills/mengmm-slides/scripts/crop_pdf_figure.py`：高分辨率裁切任意 PDF 图表并自动去白边。
  - `skills/mengmm-slides/scripts/render_preview.py`：将编译后的 PDF 渲染为逐页 PNG + 拼图总览图，用于交付前防溢出自检。
- **推荐搭配的社区配图 Skill**：
  - 论文数据图：[bigohofone/paper-figure-skill](https://github.com/bigohofone/paper-figure-skill)
  - 纯矢量方法架构图：[WonJeong0913/paper-figure](https://github.com/WonJeong0913/paper-figure)
  - 可编辑 draw.io / PPTX 架构图：[pengqianhan/codex-paper-figure-skill](https://github.com/pengqianhan/codex-paper-figure-skill) / [Thanx01/paper-figure-skill](https://github.com/Thanx01/paper-figure-skill)
