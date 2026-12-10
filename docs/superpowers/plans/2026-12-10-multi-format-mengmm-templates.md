# Mengmm Multi-Format Presentation Templates Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Reorganize `Mengmm-Beamer` into three self-contained, visually aligned presentation template directories (`latex/`, `typst/`, `pptx/`) with unified 7×3 theme colors (+ custom hex), default 16:9 / optional 4:3 aspect ratios, and multi-position optional school/organization logos.

**Architecture:** Each format lives in its own top-level directory (`latex/`, `typst/`, `pptx/`) so users can copy any single directory standalone, while sharing a documented `assets/logos/` guide at the repo root. All three implementations share the exact same 21-color `(theme, depth)` table, `100% / 75% / 50%` structural shade derivation, smoothbars top navigation chrome, 2-row footline, and 7 cover / 6 content logo positions.

**Tech Stack:** LaTeX Beamer (`pgfkeys`, `xcolor`, `tikz`, XeLaTeX/Overleaf compatible), pure native Typst (`>= 0.12`, zero third-party packages), Python 3 (`python-pptx>=1.0.0`, `Pillow>=10.0.0`, `pytest` via `uv`).

## Global Constraints

- **Three standalone directories:** `latex/`, `typst/`, `pptx/` plus shared `assets/logos/README.md` and root `README.md`.
- **Aspect ratios:** Default `16-9`, optional `4-3`.
  - LaTeX: `\documentclass[aspectratio=169]{beamer}` (`160mm × 90mm`) default; `\documentclass{beamer}` (`128mm × 96mm`) for `4-3`.
  - Typst: `25.4cm × 14.2875cm` (`16-9`) and `19.05cm × 14.2875cm` (`4-3`) — constant height.
  - PPTX: `13.333 × 7.5 in` (`16-9`) and `10.0 × 7.5 in` (`4-3`) — constant height.
- **Exact 7 × 3 Color Table (verbatim across all 3 formats):**
  - `blue`: `light=#2B4C8C`, `standard=#191970`, `deep=#0F144A` (default: `blue` / `standard`)
  - `red`: `light=#B3261E`, `standard=#8C1515`, `deep=#5E0D0D`
  - `purple`: `light=#82318E`, `standard=#660874`, `deep=#43054D`
  - `black`: `light=#454545`, `standard=#262626`, `deep=#141414`
  - `brown`: `light=#7C4D2B`, `standard=#5C3317`, `deep=#3D210E`
  - `green`: `light=#2E6F5E`, `standard=#1B4D3E`, `deep=#103227`
  - `teal`: `light=#1D6F82`, `standard=#0F4C5C`, `deep=#09313C`
  - Plus `custom-color` (`#RRGGBB`) override.
- **Structural depth derivation:** `primary` = 100%, `secondary` = 75% primary + 25% black, `dark` = 50% primary + 50% black, `tint` = 10% primary + 90% white.
- **Logo positions (exact enum names):**
  - `cover_logo_pos`: `bottom-center` (default), `top-center`, `top-left`, `top-right`, `bottom-left`, `bottom-right`, `none`
  - `content_logo_pos`: `header-right` (default), `top-right`, `bottom-right`, `bottom-left`, `watermark`, `none`
  - Optional `header_logo` overrides `logo` for `header-right` dark bar; empty `logo` hides all logo slots with zero placeholder artifacts.
- **Typst dependency constraint:** Zero `@preview/...` external package imports; pure native Typst `>= 0.12`.

---

### Task 1: Restructure LaTeX Beamer into `latex/` and Upgrade `Mengmm.sty`

**Files:**
- Move: `Mengmm.sty` → `latex/Mengmm.sty`
- Move: `new.tex` → `latex/new.tex`
- Move: `slide.tex` → `latex/slide.tex`
- Move: `ref.bib` → `latex/ref.bib`
- Move: `new.pdf` → `latex/new.pdf`
- Move: `slide.pdf` → `latex/slide.pdf`
- Move: `beamer_en.pdf` → `latex/docs/beamer_en.pdf`
- Move: `beamer_zh.pdf` → `latex/docs/beamer_zh.pdf`
- Create: `latex/README.md`
- Create: `assets/logos/README.md`

**Interfaces:**
- Produces:
  - Package options: `\usepackage[theme=blue, depth=standard]{Mengmm}`
  - Setup macro: `\mengmmsetup{theme=..., depth=..., custom-color=..., logo=..., header-logo=..., cover-logo-pos=..., content-logo-pos=..., cover-logo-height=..., content-logo-height=..., watermark-opacity=...}`
  - Cover frame helper / hooked title page: standard `\begin{frame}\titlepage\end{frame}` and `\mengmmtitleframe`, plus `\mengmmthanksframe[Thanks!]` (suppresses content corner/watermark logos on cover/thanks frames).

- [ ] **Step 1: Move existing LaTeX files into `latex/` and `latex/docs/`**

```bash
mkdir -p latex/docs assets/logos
git mv Mengmm.sty new.tex slide.tex ref.bib new.pdf slide.pdf latex/
git mv beamer_en.pdf beamer_zh.pdf latex/docs/
```

Expected: `git status` shows all 8 files cleanly renamed under `latex/`.

- [ ] **Step 2: Create `assets/logos/README.md`**

Write concise Chinese usage instructions explaining:
- Recommended formats per engine (LaTeX: PDF/PNG/EPS; Typst: SVG/PNG; PPTX: PNG/JPG).
- Recommended resolution (`>= 300px` height, transparent background).
- Tip on providing a color logo (`logo`) for white backgrounds and an optional inverted white logo (`header_logo`) for the dark `header-right` frame title bar.

- [ ] **Step 3: Upgrade `latex/Mengmm.sty` with 7×3 themes, `custom-color`, and multi-position Logos**

Implement `latex/Mengmm.sty` with:
1. `\RequirePackage{pgfkeys}`, `\RequirePackage{tikz}`, `\RequirePackage{graphicx}`.
2. Full 7×3 color lookup command `\mengmm@applytheme` using `\definecolor{Mengmm}{HTML}{...}` for all 21 `(theme, depth)` pairs plus `\mengmm@customcolor` override, updating `structure`, `palette primary/secondary/tertiary/quaternary`, `footline`, `frametitle`, `title`, `block title`, `block title example`, `sidebar`.
3. `\DeclareOptionBeamer{theme}[blue]{...}`, `\DeclareOptionBeamer{depth}[standard]{...}`, `\ProcessOptionsBeamer`, plus `\newcommand{\mengmmsetup}[1]{\pgfkeys{/mengmm/.cd, #1}\mengmm@applytheme}` so both package options and runtime `\mengmmsetup{...}` work seamlessly.
4. Keep the exact `smoothbars` outer theme (`footline=authorinstitutetitle,subsection=false`), custom 2-row `footline` (`\insertshortauthor`, `\thesubsection. \insertsubsectionhead`, `\insertshortinstitute` on row 1; `\insertshorttitle`, `\alph{subsubsection}. \insertsubsubsectionhead`, `\insertframenumber~\frameofframes~\inserttotalframenumber` on row 2), `circles` inner theme, `bibliography item` `[text]`, `caption` `[numbered]`, empty `navigation symbols`.
5. Title page & thanks frame tracking booleans `\newif\ifmengmm@istitle`, `\newif\ifmengmm@isthanks`, reset via `\addtobeamertemplate{frame begin}{}{\global\mengmm@istitlefalse\global\mengmm@isthanksfalse}`? Wait: `frame begin` runs at start of frame before `\titlepage`, whereas `background` renders BEFORE frame body! So for corner logos on cover page, provide `\mengmmtitleframe` (which sets `\mengmm@istitletrue` BEFORE `\begin{frame}` and resets after `\end{frame}`) AND `\mengmmthanksframe[Thanks!]` (which sets `\mengmm@isthankstrue` before `\begin{frame}`), while STILL supporting standard `\begin{frame}\titlepage\end{frame}` for `top-center` and `bottom-center` (rendered directly inside `title page` template) and `header-right` (rendered inside `frametitle`, absent on title page)! Also detect `\ifnum\c@framenumber=1` fallback only when `\mengmm@istitle` is explicitly set or via `\mengmmtitleframe` (document `\mengmmtitleframe` clearly in `new.tex` and `slide.tex`).
6. Custom `frametitle` template preserving `smoothbars` shading/padding while placing `\mengmm@headerlogo` (fallback `\mengmm@logo`) vertically centered on the right when `content-logo-pos=header-right` and logo is non-empty.
7. Single-pass `background` template using `\begin{tikzpicture}` with `(0,0)` to `(\paperwidth,\paperheight)` placing:
   - Cover corner logos (`top-left`, `top-right`, `bottom-left`, `bottom-right`) when `\ifmengmm@istitle` is true.
   - Content logos (`top-right`, `bottom-right`, `bottom-left`, `watermark` with `opacity=\mengmm@watermarkopacity`) when `\ifmengmm@istitle` is false and `\ifmengmm@isthanks` is false.

- [ ] **Step 4: Update `latex/new.tex`, `latex/slide.tex`, and create `latex/README.md`**

- `latex/new.tex`: Default `\documentclass[aspectratio=169]{beamer}` (with commented 4:3 option), `\usepackage{Mengmm}` + commented `\mengmmsetup{...}` block showing theme/depth/custom-color/logo options, uses `\mengmmtitleframe`, TOC frame, one starter content frame, and `\mengmmthanksframe`.
- `latex/slide.tex`: Default `\documentclass[aspectratio=169]{beamer}`, preserves all original Chinese demo frames (with `\mengmmtitleframe` enabled, `\mengmmthanksframe` at end, and one concise frame showcasing the new theme & logo options).
- `latex/README.md`: Overleaf XeLaTeX compilation guide, 16:9 / 4:3 switching, theme/depth table, Logo setup guide.

- [ ] **Step 5: Run static validation script on `latex/`**

Run Python script via Shell to verify:
1. Balanced `{}` braces in `latex/Mengmm.sty`, `latex/new.tex`, `latex/slide.tex` (ignoring escaped `\{`/`\}` and `%` comments).
2. All 21 hex color values from the Global Constraints appear in `latex/Mengmm.sty`.
3. `\makeatletter` / `\makeatother` and `\mode<presentation>` / `\mode<all>` are properly paired.

Expected: `LaTeX static verification PASSED`.

- [ ] **Step 6: Commit Task 1**

```bash
git add assets/logos/README.md latex/
git commit -m "refactor(latex): move Beamer template into latex/ with themes and logo support"
```

---

### Task 2: Build Pure-Native Typst Theme and Examples in `typst/`

**Files:**
- Create: `typst/mengmm.typ`
- Create: `typst/new.typ`
- Create: `typst/slide.typ`
- Create: `typst/ref.bib`
- Create: `typst/README.md`

**Interfaces:**
- Produces in `typst/mengmm.typ`:
  - `mengmm-themes` dictionary (7 × 3 hex map)
  - `resolve-palette(theme: "blue", depth: "standard", custom-color: none)` → dict `(primary, secondary, dark, tint, text, muted, white)`
  - `mengmm-theme(title: ..., subtitle: none, author: ..., institute: ..., date: ..., short-title: auto, short-author: auto, short-institute: auto, aspect-ratio: "16-9", theme: "blue", depth: "standard", custom-color: none, logo: none, header-logo: none, cover-logo-pos: "bottom-center", content-logo-pos: "header-right", cover-logo-height: 1.2cm, content-logo-height: 0.7cm, watermark-opacity: 0.08, frame-separator: "/", body)`
  - `title-slide()`
  - `outline-slide(title: none)`
  - `section(name)` / `subsection(name)` / `subsubsection(name)`
  - `slide(title: none, subtitle: none, body)`
  - `block-box(title: none, body)`
  - `example-block(title: none, body)`
  - `cols(widths: auto, gutter: 1.2em, ..bodies)`
  - `thanks-slide(text: "Thanks!")`

- [ ] **Step 1: Install `typst` CLI via Homebrew**

```bash
brew install typst && typst --version
```

Expected: `typst 0.12.x` or `0.13.x` installed cleanly.

- [ ] **Step 2: Implement `typst/mengmm.typ`**

Implement complete zero-dependency Typst theme:
1. Exact 7×3 color table + `resolve-palette` using `color.mix((primary, 75%), (black, 25%))`, `color.mix((primary, 50%), (black, 50%))`, `color.mix((primary, 10%), (white, 90%))`.
2. Page geometry: `16-9` → `width: 25.4cm, height: 14.2875cm`; `4-3` → `width: 19.05cm, height: 14.2875cm`.
3. Metadata tracking (`<mengmm-section>`, `<mengmm-subsection>`, `<mengmm-subsubsection>`, `<mengmm-slide>`, `<mengmm-page-kind>`).
4. Top `smoothbars` header (`#dark` bar with subtle bottom gradient shadow): queries all `<mengmm-section>` and `<mengmm-slide>` markers; renders section titles horizontally (active section white, others 55% white), and beneath each section renders a single row of clickable dots (`link(loc)`) — filled white circle for current slide, hollow white circle for others.
5. 2-row footline (`#primary` row 1 + `#dark` row 2): queries active subsection & subsubsection before current slide; displays `short-author` / `N. subsection` / `short-institute` on row 1 and `short-title` / `a. subsubsection` / `page / total` on row 2.
6. Cover, content, and thanks logo placement supporting all 7 `cover-logo-pos` values and all 6 `content-logo-pos` values (including white-veil `watermark` and `header-right` inside frametitle bar with `header-logo` fallback to `logo`).
7. Styled `list` (primary filled circle bullets), `enum` (primary filled circle white numbers matching Beamer `circles`), `block-box`, `example-block`, `outline-slide`, `title-slide`, `thanks-slide`, `cols`.
8. Cross-platform CJK sans-serif font fallback list so Chinese renders cleanly everywhere.

- [ ] **Step 3: Create `typst/new.typ`, `typst/slide.typ`, `typst/ref.bib`, and `typst/README.md`**

- `typst/new.typ`: Concise starter template matching `latex/new.tex` with commented theme/depth/aspect-ratio/logo examples.
- `typst/slide.typ`: Full showcase mirroring `latex/slide.tex` (cover, TOC, sections/subsections/subsubsections, bullets, Word vs Typst comparison table, numbered & unnumbered math equations, `example-block` & `block-box`, code + output two-column slides, theme/logo usage guide, bibliography via `ref.bib`, `Thanks!` slide).
- `typst/ref.bib`: Same BibTeX entry as `latex/ref.bib`.
- `typst/README.md`: Typst CLI & Web App usage, theme/depth options, Logo positions, 16:9 / 4:3 switching.

- [ ] **Step 4: Compile and verify Typst templates + feature matrix**

1. Compile `typst/new.typ` and `typst/slide.typ` into `/tmp/mengmm_typst_check/`:
```bash
mkdir -p /tmp/mengmm_typst_check
typst compile --root . typst/new.typ /tmp/mengmm_typst_check/new.pdf
typst compile --root . typst/slide.typ /tmp/mengmm_typst_check/slide.pdf
```
2. Run a matrix test compiling temporary `.typ` wrappers testing:
   - `4-3` aspect ratio
   - Different themes & depths (`red/deep`, `purple/light`, `green/standard`, `custom-color: rgb("#2C3E50")`)
   - Temporary generated PNG logo across `cover-logo-pos` (`top-right`, `bottom-center`, `top-center`) and `content-logo-pos` (`header-right`, `bottom-right`, `watermark`, `none`).
3. Render `slide.pdf` pages from `/tmp/mengmm_typst_check/slide.pdf` to PNG using macOS PDFKit (`swift`) and inspect visually with `Read` to confirm visual parity with Mengmm Beamer (header smoothbars, frametitle, 2-row footline, TOC circles, blocks, no overflow).

Expected: Zero Typst errors/warnings and visually clean slides.

- [ ] **Step 5: Commit Task 2**

```bash
git add typst/
git commit -m "feat(typst): add zero-dependency Mengmm Typst theme and templates"
```

---

### Task 3: Build PPTX Theme Engine, Layout Renderer, CLI Generator, Tests, and Prebuilt Decks in `pptx/`

**Files:**
- Create: `pptx/requirements.txt`
- Create: `pptx/themes.py`
- Create: `pptx/layouts.py`
- Create: `pptx/generate_mengmm.py`
- Create: `pptx/config.example.json`
- Create: `pptx/tests/test_pptx_generator.py`
- Create: `pptx/mengmm_16x9.pptx` (generated)
- Create: `pptx/mengmm_4x3.pptx` (generated)
- Create: `pptx/README.md`

**Interfaces:**
- `pptx/themes.py` produces:
  - `THEMES: dict[str, dict[str, str]]`
  - `VALID_THEMES`, `VALID_DEPTHS`
  - `ThemePalette` dataclass (`primary`, `secondary`, `dark`, `tint`, `text`, `muted`, `white`, `border` as `RGBColor`)
  - `resolve_palette(theme: str = "blue", depth: str = "standard", custom_color: str | None = None) -> ThemePalette`
- `pptx/layouts.py` produces:
  - `VALID_ASPECT_RATIOS`, `VALID_COVER_LOGO_POS`, `VALID_CONTENT_LOGO_POS`
  - `DeckConfig` dataclass
  - `SlideGeometry` dataclass + `get_geometry(aspect_ratio: str) -> SlideGeometry`
  - `build_presentation(config: DeckConfig) -> Presentation`
- `pptx/generate_mengmm.py` produces:
  - `parse_args(argv)` / `load_config(args) -> DeckConfig` / `main(argv=None) -> int`

- [ ] **Step 1: Write `pptx/requirements.txt` and failing unit test suite `pptx/tests/test_pptx_generator.py`**

Create `pptx/requirements.txt`:
```text
python-pptx>=1.0.0
Pillow>=10.0.0
```

Create `pptx/tests/test_pptx_generator.py` testing:
1. All 7×3 `(theme, depth)` hex colors match spec verbatim; `secondary` = 75% mixed with black, `dark` = 50% mixed with black.
2. `custom_color` (`#2C3E50` and `2C3E50`) overrides theme/depth; invalid theme/depth/hex raises `ValueError`.
3. `16-9` generates `13.333 × 7.5 in` (`±0.01 in`); `4-3` generates `10.0 × 7.5 in`.
4. No-logo deck generates zero `Picture` shapes across all slides.
5. With a temporary 200×100 PNG logo generated via Pillow:
   - Every `cover_logo_pos` in `["bottom-center", "top-center", "top-left", "top-right", "bottom-left", "bottom-right"]` adds exactly 1 picture on the cover slide within slide bounds; `"none"` adds 0.
   - Every `content_logo_pos` in `["header-right", "top-right", "bottom-right", "bottom-left", "watermark"]` adds 1 picture on content slides within bounds; `"none"` adds 0; `"watermark"` sets DrawingML `<a:alphaModFix>` with expected `amt` (`int(opacity * 100000)`).
   - `header_logo` is used instead of `logo` when `content_logo_pos == "header-right"`.
   - Missing logo path raises `FileNotFoundError`.
6. Both `demo` and `starter` modes produce valid `.pptx` files with accurate `page / total` footline strings.
7. CLI `main([...])` exits 0 and writes output `.pptx` from CLI args and from `--config`.

- [ ] **Step 2: Run test suite to verify it fails before implementation**

Run:
```bash
uv run --with python-pptx --with pillow --with pytest pytest pptx/tests/test_pptx_generator.py -v
```
Expected: FAIL with `ModuleNotFoundError: No module named 'themes'`.

- [ ] **Step 3: Implement `pptx/themes.py`**

Implement `THEMES`, `ThemePalette`, hex parsing (`#RRGGBB` / `RRGGBB`), black/white mixing helpers, and `resolve_palette(...)` with clear Chinese error messages.

- [ ] **Step 4: Implement `pptx/layouts.py`**

Implement:
- `DeckConfig` & `SlideGeometry` (`16-9` and `4-3` exact layout metrics).
- Slide Master / Layout branding helper (applies theme font and background defaults so user-added slides in PowerPoint feel cohesive).
- Chrome renderers:
  - `smoothbars` top bar (`#dark` rectangle + subtle `#secondary` accent bottom line + horizontal section labels + oval dots below each section, filled for active slide, hollow outline for others).
  - `frametitle` bar (`#primary` rectangle + left title + optional `header-right` logo).
  - 2-row footline (`#primary` row 1: author / subsection / institute; `#dark` row 2: title / subsubsection / `page / total`).
- Logo placement helper with Pillow aspect-ratio preservation, safe margins, and DrawingML `<a:alphaModFix amt="..."/>` XML injection for `watermark`.
- Slide builders for `starter` mode (Cover, TOC, Content Template, Thanks) and `demo` mode (Cover, TOC, Bullet Overview, Two-Column Comparison, Styled Table, Block & Example Block, Theme & Logo Guide, Thanks).

- [ ] **Step 5: Implement `pptx/generate_mengmm.py`, `pptx/config.example.json`, and `pptx/README.md`**

- Full argparse CLI + `--config` JSON support (CLI overrides JSON).
- `pptx/config.example.json` demonstrating all fields with sensible defaults.
- `pptx/README.md` with quick-start (both direct PowerPoint usage and CLI regeneration examples).

- [ ] **Step 6: Run tests and generate prebuilt `mengmm_16x9.pptx` and `mengmm_4x3.pptx`**

```bash
uv run --with python-pptx --with pillow --with pytest pytest pptx/tests/test_pptx_generator.py -v
uv run --with python-pptx --with pillow python3 pptx/generate_mengmm.py --aspect-ratio 16-9 --output pptx/mengmm_16x9.pptx
uv run --with python-pptx --with pillow python3 pptx/generate_mengmm.py --aspect-ratio 4-3 --output pptx/mengmm_4x3.pptx
```

Expected: All pytest cases PASS and both `.pptx` files are created cleanly.

- [ ] **Step 7: Commit Task 3**

```bash
git add pptx/
git commit -m "feat(pptx): add Mengmm PPTX generator, tests, and prebuilt 16:9 / 4:3 templates"
```

---

### Task 4: Root Documentation & Cross-Format Consistency Verification

**Files:**
- Modify: `README.md`

**Interfaces:**
- Consumes: All 3 directories (`latex/`, `typst/`, `pptx/`) and `assets/logos/`.
- Produces: Unified root `README.md` serving as entry point for all users.

- [ ] **Step 1: Rewrite root `README.md`**

Include:
1. Project introduction & heritage (`tuna/THU-Beamer-Theme` → `Mengmm` multi-format suite).
2. Repository directory tree (`latex/`, `typst/`, `pptx/`, `assets/logos/`).
3. Quick-start commands for each of the 3 formats.
4. Full 7×3 theme color table + custom hex usage comparison across LaTeX / Typst / PPTX.
5. Aspect ratio (`16:9` default / `4:3` optional) & Logo configuration cheat sheet (all 7 cover positions & 6 content positions).

- [ ] **Step 2: Run final cross-format verification suite**

Run a verification command checking:
1. All 21 Hex color codes exist identically in `latex/Mengmm.sty`, `typst/mengmm.typ`, and `pptx/themes.py`.
2. `typst compile --root . typst/new.typ /tmp/final_new.pdf` and `typst compile --root . typst/slide.typ /tmp/final_slide.pdf` succeed with exit code 0.
3. `uv run --with python-pptx --with pillow --with pytest pytest pptx/tests/test_pptx_generator.py -v` passes 100%.
4. `pptx/mengmm_16x9.pptx` and `pptx/mengmm_4x3.pptx` open cleanly with `python-pptx` and match expected dimensions.
5. `git status` is clean of temporary artifacts.

- [ ] **Step 3: Commit Task 4**

```bash
git add README.md
git commit -m "docs: update root README for LaTeX, Typst, and PPTX templates"
```
