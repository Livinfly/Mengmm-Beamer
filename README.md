# Mengmm Presentation Template Suite (LaTeX Beamer / Typst / PowerPoint)

**English** | [中文文档](README.zh.md)

Evolved from [**tuna/THU-Beamer-Theme**](https://github.com/tuna/THU-Beamer-Theme), this repository provides three visually unified, self-contained presentation template implementations — **LaTeX Beamer**, **pure-native Typst**, and **PowerPoint (`.pptx`)** — plus a built-in full-scenario AI Agent Skill (`mengmm-slides`).

> **Legacy version**: The original single-directory LaTeX Beamer template is preserved verbatim on the [`pure-origin`](https://github.com/Livinfly/Mengmm-Beamer/tree/pure-origin) branch.

---

## Visual Preview

### Classic Layout & Core Components (`Blue / Standard · 16:9`)

![Mengmm Overview Preview](assets/previews/overview_grid.png)

### Multi-Theme Depths & Optional School / Organization Logo Positions

![Mengmm Themes and Logo Gallery](assets/previews/themes_gallery.png)

---

## Directory Layout

```text
Mengmm-Beamer/
├── latex/               # LaTeX Beamer template (Overleaf & local XeLaTeX ready)
├── typst/               # Zero-dependency native Typst template (Typst >= 0.12)
├── pptx/                # Prebuilt 16:9 & 4:3 .pptx templates + Python CLI/JSON generator
├── skills/
│   └── mengmm-slides/   # Full-scenario Agent Skill (academic, tech, business, pitch, teaching)
├── .cursor/skills/      # Project-level Cursor symlink -> skills/mengmm-slides
└── assets/
    └── logos/           # Optional school/org logo guide (bundled with PKU seal examples)
```

Each format directory can be copied and used independently. See per-format docs for full details:
- [`latex/README.md`](latex/README.md) (Original Overleaf preview: [OverLeaf new](https://cn.overleaf.com/read/kfgjsfmfbjxq#a61413))
- [`typst/README.md`](typst/README.md)
- [`pptx/README.md`](pptx/README.md)

---

## Key Features

1. **Classic Mengmm Visual Grammar**: Top `smoothbars` navigation with single-row section dots, full-width deep frame title bar, circled bullet & TOC numbering, two-row footline (`author / subsection / institute` + `title / subsubsection / page`), title banner cover, and `Thanks!` closing slide.
2. **Widescreen `16:9` Default + One-Line `4:3` Toggle**: Consistent across LaTeX, Typst, and PPTX.
3. **7 Theme Hues × 3 Depth Levels + Custom Hex**: Automatically derives `100%` primary, `75%` secondary, and `50%` dark structural shades.
4. **Flexible Optional School / Organization Logo**: Hidden with zero placeholder when unset; supports 7 cover positions, 6 content positions (including `watermark`), and an optional inverted `header-logo` for the dark frame title bar.

---

## Theme Colors & Depths (Identical Across All 3 Formats)

| `theme` | `light` | `standard` (default) | `deep` |
| :--- | :---: | :---: | :---: |
| `blue` (default) | `#2B4C8C` | `#191970` | `#0F144A` |
| `red` | `#B3261E` | `#8C1515` | `#5E0D0D` |
| `purple` | `#82318E` | `#660874` | `#43054D` |
| `black` | `#454545` | `#262626` | `#141414` |
| `brown` | `#7C4D2B` | `#5C3317` | `#3D210E` |
| `green` | `#2E6F5E` | `#1B4D3E` | `#103227` |
| `teal` | `#1D6F82` | `#0F4C5C` | `#09313C` |

Any custom 6-digit hex color (`custom-color` / `custom_color`) is also supported and overrides `theme` + `depth`.

---

## Optional Logo Positions

Sample PKU logos (`.svg`, `.pdf`, 1024×1024 transparent `.png`, both color and inverted white) are included in [`assets/logos/`](assets/logos/README.md) for immediate testing:

- **Cover (`cover-logo-pos` / `cover_logo_pos`)**: `bottom-center` (default) | `top-center` | `top-left` | `top-right` | `bottom-left` | `bottom-right` | `none`
- **Content (`content-logo-pos` / `content_logo_pos`)**: `header-right` (default) | `top-right` | `bottom-right` | `bottom-left` | `watermark` | `none`
- **Header inverted logo (`header-logo` / `header_logo`)**: Optional white logo for the dark `header-right` title bar; falls back to `logo` when omitted.

---

## Local Environment Setup & Quick Start

Clone the repository first:

```bash
git clone https://github.com/Livinfly/Mengmm-Beamer.git
cd Mengmm-Beamer
```

### 1. LaTeX Beamer (`latex/`)

- **Cloud (zero install)**: Upload `latex/` to **Overleaf** and set **Menu → Compiler → XeLaTeX**.
- **Local TeX setup**:
  - **macOS**: `brew install --cask mactex` (or `mactex-no-gui`)
  - **Ubuntu / Debian**: `sudo apt install texlive-xetex texlive-lang-chinese texlive-latex-extra latexmk`
  - **Windows**: Install [TeX Live](https://tug.org/texlive/) or [MiKTeX](https://miktex.org/)
- **Compile & customize**:
  ```bash
  cd latex
  latexmk -xelatex new.tex        # or: xelatex new.tex (run twice for TOC & page totals)
  ```
  ```latex
  \documentclass[aspectratio=169]{beamer} % Remove option for 4:3
  \usepackage[theme=red, depth=standard]{Mengmm}
  \mengmmsetup{
    logo=../assets/logos/pku_logo.pdf,
    header-logo=../assets/logos/pku_logo_white.pdf,
    cover-logo-pos=top-center,
    content-logo-pos=header-right,
  }
  ```

### 2. Typst (`typst/`) — Zero External Packages

- **Local Typst setup** (`>= 0.12`):
  - **macOS**: `brew install typst`
  - **Windows**: `winget install Typst.Typst` (or `scoop install typst`)
  - **Linux**: `cargo install --locked typst-cli` or download a prebuilt binary from [typst/typst Releases](https://github.com/typst/typst/releases)
  - **IDE / Cloud**: Install the **Tinymist Typst** extension in VS Code / Cursor for live preview, or upload `typst/` to [Typst Web App](https://typst.app/).
- **Compile & live watch**:
  ```bash
  typst compile --root . typst/new.typ typst/new.pdf
  typst watch --root . typst/slide.typ typst/slide.pdf
  ```
  ```typst
  #import "mengmm.typ": *

  #show: mengmm-theme.with(
    title: "Presentation Title",
    author: "Author",
    institute: "University",
    aspect-ratio: "16-9", // or "4-3"
    theme: "green",
    depth: "standard",
    logo: "../assets/logos/pku_logo.svg",
    header-logo: "../assets/logos/pku_logo_white.svg",
    cover-logo-pos: "bottom-center",
    content-logo-pos: "watermark",
  )
  ```

### 3. PowerPoint (`pptx/`)

- **GUI (zero install)**: Open [`pptx/mengmm_16x9.pptx`](pptx/mengmm_16x9.pptx) or [`pptx/mengmm_4x3.pptx`](pptx/mengmm_4x3.pptx) directly in PowerPoint, WPS, or Keynote.
- **Local Python generator setup** (Python `>= 3.10`):
  - **Option A (`uv`, recommended — no global packages)**: Install [uv](https://docs.astral.sh/uv/) (`brew install uv` / `curl -LsSf https://astral.sh/uv/install.sh | sh`) and run directly:
    ```bash
    uv run --with python-pptx --with pillow python3 pptx/generate_mengmm.py \
      --theme red --depth standard --aspect-ratio 16-9 \
      --logo assets/logos/pku_logo.png \
      --header-logo assets/logos/pku_logo_white.png \
      --slides-json pptx/slides.example.json \
      --output my_deck.pptx
    ```
  - **Option B (`venv` + `pip`)**:
    ```bash
    python3 -m venv .venv && source .venv/bin/activate
    pip install -r pptx/requirements.txt
    python3 pptx/generate_mengmm.py --slides-json pptx/slides.example.json --output my_deck.pptx
    ```

---

## Built-in Agent Skill: `mengmm-slides`

This repository ships with a full-scenario presentation Agent Skill at [`skills/mengmm-slides/SKILL.md`](skills/mengmm-slides/SKILL.md), symlinked into `.cursor/skills/mengmm-slides` for automatic discovery in Cursor (and compatible with Claude Code / Codex).

- **5 Scenario Playbooks**: Academic talks & defenses, tech/architecture reviews, business/OKR reports, product pitches, and teaching/workshops ([`references/scenarios.md`](skills/mengmm-slides/references/scenarios.md)).
- **Bundled Scripts**:
  - `skills/mengmm-slides/scripts/theme_chart.py` — Palette-synced vector `.pdf` + 300 DPI `.png` chart generator (sample: `skills/mengmm-slides/examples/chart.example.json`).
  - `skills/mengmm-slides/scripts/crop_pdf_figure.py` — High-DPI PDF figure/table cropper with automatic whitespace trimming.
  - `skills/mengmm-slides/scripts/render_preview.py` — Renders PDF slides to PNGs + contact-sheet grid for visual QA before delivery.

![Palette-Synced Chart Preview](assets/previews/chart_demo.png)
- **Recommended Companion Community Skills**:
  - Scientific plots: [bigohofone/paper-figure-skill](https://github.com/bigohofone/paper-figure-skill)
  - Vector architecture diagrams: [WonJeong0913/paper-figure](https://github.com/WonJeong0913/paper-figure)
  - Editable draw.io / PPTX diagrams: [pengqianhan/codex-paper-figure-skill](https://github.com/pengqianhan/codex-paper-figure-skill) / [Thanx01/paper-figure-skill](https://github.com/Thanx01/paper-figure-skill)
