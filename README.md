# Mengmm 演示模板套件（LaTeX Beamer / Typst / PowerPoint）

由 [**tuna/THU-Beamer-Theme**](https://github.com/tuna/THU-Beamer-Theme) 演进而来，现提供 **LaTeX Beamer**、**Typst（纯原生零依赖）**、**PowerPoint（.pptx）** 三套视觉高度一致、目录彼此独立的演示模板。

## 目录结构

```text
Mengmm-Beamer/
├── latex/           # LaTeX Beamer 模板（可单独上传 Overleaf，编译器选 XeLaTeX）
├── typst/           # 纯原生零外部依赖 Typst 模板（Typst >= 0.12，离线即用）
├── pptx/            # 预生成 16:9 / 4:3 .pptx 模板 + Python 定制生成器
└── assets/
    └── logos/       # 可选学校 / 组织 Logo 放置指南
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
- 或用脚本定制配色、画幅与 Logo 后一键生成：
```bash
uv run --with python-pptx --with pillow python3 pptx/generate_mengmm.py \
  --theme purple --depth standard --aspect-ratio 16-9 \
  --logo assets/logos/school.png \
  --cover-logo-pos top-center \
  --content-logo-pos bottom-right \
  --output custom_slides.pptx
```
