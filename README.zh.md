# Mengmm 演示模板套件（LaTeX Beamer / Typst / PowerPoint）

[English](README.md) | **中文文档**

由 [**tuna/THU-Beamer-Theme**](https://github.com/tuna/THU-Beamer-Theme) 演进而来，现提供 **LaTeX Beamer**、**纯原生零依赖 Typst**、**PowerPoint（`.pptx`）** 三套视觉高度一致、目录彼此独立的演示模板，并内置全场景 AI Agent Skill（`mengmm-slides`）。

> **原始旧版备份**：重构前的原始单目录 LaTeX Beamer 内容已完整保留在 [`pure-origin`](https://github.com/Livinfly/Mengmm-Beamer/tree/pure-origin) 分支。

---

## 效果预览

### 经典骨架与核心组件（`Blue / Standard · 16:9`）

![Mengmm 基础版式效果总览](assets/previews/overview_grid.png)

### 多主题配色深度与可选学校 / 组织 Logo 位置

![Mengmm 多主题与多位置 Logo 预览](assets/previews/themes_gallery.png)

---

## 目录结构

```text
Mengmm-Beamer/
├── latex/               # LaTeX Beamer 模板（可单独上传 Overleaf，编译器选 XeLaTeX）
├── typst/               # 纯原生零外部依赖 Typst 模板（Typst >= 0.12，离线即用）
├── pptx/                # 预生成 16:9 / 4:3 .pptx 模板 + Python 定制生成器（支持 --slides-json）
├── skills/
│   └── mengmm-slides/   # 全场景 AI Agent Skill（学术/技术/业务/路演/教学，含出图、裁图与视觉自检脚本）
├── .cursor/skills/      # Cursor 项目级自动发现软链接 -> skills/mengmm-slides
└── assets/
    └── logos/           # 学校 / 组织 Logo 指南（已内置 PKU 校徽三端示例）
```

各目录均可独立拷贝使用，详细文档见：
- [`latex/README.md`](latex/README.md)（原 Overleaf 预览：[OverLeaf 查看 new](https://cn.overleaf.com/read/kfgjsfmfbjxq#a61413)）
- [`typst/README.md`](typst/README.md)
- [`pptx/README.md`](pptx/README.md)

---

## 核心特性

1. **经典 Mengmm 视觉骨架**：顶部 `smoothbars` 单行章节小圆点导航栏、深色全宽标题栏、圆形列表与目录编号、双行深色页脚（作者 / 小节 / 机构 + 题目 / 子小节 / 页码）、横幅封面与 `Thanks!` 尾页。
2. **默认 `16:9` 宽屏，一键切换 `4:3`**：LaTeX / Typst / PPTX 三端统一支持。
3. **7 大色系 × 3 档深度 + 自定义色**：每个主色自动按 `100% / 75% / 50%` 派生三层结构深浅。
4. **多位置可选学校 / 组织 Logo**：不设置路径时完全隐藏、零占位；支持封面 7 种与正文 6 种位置自由组合，并支持为深色标题栏单独提供反白 `header-logo`。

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

另支持直接传入任意 6 位十六进制自定义主色（`custom-color` / `custom_color`）。

---

## 可选学校 / 组织 Logo 位置

[`assets/logos/`](assets/logos/README.md) 已内置北京大学校徽三端格式示例（`.svg`、`.pdf`、1024×1024 透明 `.png`，含彩色原版与反白版），取消注释即可直接测试：

- **封面位置 (`cover-logo-pos` / `cover_logo_pos`)**：`bottom-center`（默认）\| `top-center` \| `top-left` \| `top-right` \| `bottom-left` \| `bottom-right` \| `none`
- **正文位置 (`content-logo-pos` / `content_logo_pos`)**：`header-right`（默认）\| `top-right` \| `bottom-right` \| `bottom-left` \| `watermark`（半透明居中水印）\| `none`
- **反白 Logo (`header-logo` / `header_logo`)**：深色标题栏右侧专用，留空时自动复用 `logo`。

---

## 本地环境构建与快速使用

先克隆仓库：

```bash
git clone https://github.com/Livinfly/Mengmm-Beamer.git
cd Mengmm-Beamer
```

### 1. LaTeX Beamer（`latex/`）

- **云端零配置**：直接上传 `latex/` 到 **Overleaf**，在 **Menu → Compiler** 中选择 **XeLaTeX**。
- **本地环境搭建**：
  - **macOS**：`brew install --cask mactex`（或无 GUI 版 `mactex-no-gui`）
  - **Ubuntu / Debian**：`sudo apt install texlive-xetex texlive-lang-chinese texlive-latex-extra latexmk`
  - **Windows**：安装 [TeX Live](https://tug.org/texlive/) 或 [MiKTeX](https://miktex.org/)
- **本地编译与配置**：
  ```bash
  cd latex
  latexmk -xelatex new.tex        # 或执行两次 xelatex new.tex（更新目录与总页数）
  ```
  ```latex
  \documentclass[aspectratio=169]{beamer} % 去掉选项即可切换 4:3
  \usepackage[theme=red, depth=standard]{Mengmm}
  \mengmmsetup{
    logo=../assets/logos/pku_logo.pdf,
    header-logo=../assets/logos/pku_logo_white.pdf,
    cover-logo-pos=top-center,
    content-logo-pos=header-right,
  }
  ```

### 2. Typst（`typst/`）—— 纯原生零外部依赖

- **本地环境搭建**（要求 Typst `>= 0.12`）：
  - **macOS**：`brew install typst`
  - **Windows**：`winget install Typst.Typst`（或 `scoop install typst`）
  - **Linux**：`cargo install --locked typst-cli`，或从 [typst/typst Releases](https://github.com/typst/typst/releases) 下载单文件可执行程序
  - **IDE / 云端**：VS Code / Cursor 安装 **Tinymist Typst** 插件即可实时预览；也可直接上传至 [Typst Web App](https://typst.app/)。
- **本地编译与实时监听**：
  ```bash
  typst compile --root . typst/new.typ typst/new.pdf
  typst watch --root . typst/slide.typ typst/slide.pdf
  ```
  ```typst
  #import "mengmm.typ": *

  #show: mengmm-theme.with(
    title: "报告题目",
    author: "作者",
    institute: "某某大学",
    aspect-ratio: "16-9", // 或 "4-3"
    theme: "green",
    depth: "standard",
    logo: "../assets/logos/pku_logo.svg",
    header-logo: "../assets/logos/pku_logo_white.svg",
    cover-logo-pos: "bottom-center",
    content-logo-pos: "watermark",
  )
  ```

### 3. PowerPoint（`pptx/`）

- **直接编辑（零依赖）**：双击打开 [`pptx/mengmm_16x9.pptx`](pptx/mengmm_16x9.pptx) 或 [`pptx/mengmm_4x3.pptx`](pptx/mengmm_4x3.pptx)，用 PowerPoint / WPS / Keynote 直接修改即可。
- **本地 Python 脚本环境搭建**（Python `>= 3.10`）：
  - **方式 A（推荐 `uv`，免污染全局环境）**：安装 [uv](https://docs.astral.sh/uv/)（macOS: `brew install uv`）后直接一键运行：
    ```bash
    uv run --with python-pptx --with pillow python3 pptx/generate_mengmm.py \
      --theme red --depth standard --aspect-ratio 16-9 \
      --logo assets/logos/pku_logo.png \
      --header-logo assets/logos/pku_logo_white.png \
      --slides-json pptx/slides.example.json \
      --output my_deck.pptx
    ```
  - **方式 B（传统 `venv` + `pip`）**：
    ```bash
    python3 -m venv .venv && source .venv/bin/activate
    pip install -r pptx/requirements.txt
    python3 pptx/generate_mengmm.py --slides-json pptx/slides.example.json --output my_deck.pptx
    ```

---

## 内置 Agent Skill：`mengmm-slides`

本仓库内置全场景演示组织 Skill（[`skills/mengmm-slides/SKILL.md`](skills/mengmm-slides/SKILL.md)），并已通过 `.cursor/skills/mengmm-slides` 配置项目级自动发现，同时兼容 **Claude Code** / **Codex**。

- **覆盖 5 大场景**：学术汇报/答辩、技术架构评审/复盘、业务周报/季度总结、产品发布/Pitch 路演、教学课件/Workshop（见 [`references/scenarios.md`](skills/mengmm-slides/references/scenarios.md)）。
- **配套脚本**：
  - `skills/mengmm-slides/scripts/theme_chart.py`：自动同步 Mengmm 7×3 主题色的矢量 PDF + 300 DPI PNG 数据图生成器（示例：`skills/mengmm-slides/examples/chart.example.json`）。
  - `skills/mengmm-slides/scripts/crop_pdf_figure.py`：高分辨率裁切任意 PDF 图表并自动去白边。
  - `skills/mengmm-slides/scripts/render_preview.py`：将编译后的 PDF 渲染为逐页 PNG + 拼图总览图，用于交付前防溢出自检。

![Mengmm 配色同步数据图预览](assets/previews/chart_demo.png)
- **推荐搭配的社区配图 Skill**：
  - 论文数据图：[bigohofone/paper-figure-skill](https://github.com/bigohofone/paper-figure-skill)
  - 纯矢量方法架构图：[WonJeong0913/paper-figure](https://github.com/WonJeong0913/paper-figure)
  - 可编辑 draw.io / PPTX 架构图：[pengqianhan/codex-paper-figure-skill](https://github.com/pengqianhan/codex-paper-figure-skill) / [Thanx01/paper-figure-skill](https://github.com/Thanx01/paper-figure-skill)
