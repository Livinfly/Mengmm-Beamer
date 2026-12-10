# Mengmm 多格式演示模板（LaTeX / Typst / PPTX）设计规范

- **日期**：2026-12-10
- **状态**：待审阅
- **范围**：将现有单目录 LaTeX Beamer 模板重构为 `latex/`、`typst/`、`pptx/` 三个独立且视觉一致的演示模板目录，并统一支持 **多主题色 × 多深度档位**、**默认 16:9 + 可选 4:3 画幅** 以及 **多位置可选学校/组织 Logo**。

---

## 1. 背景与目标

当前仓库 `Mengmm-Beamer` 是一个基于 `THU-Beamer-Theme` 演进的 LaTeX Beamer 主题，视觉特征鲜明：
- 午夜蓝主色 `#191970` + 三层深浅结构（100% / 75% / 50%）
- 顶部 `smoothbars` 章节导航栏（每节下方单行圆点进度指示）
- 深色全宽页标题栏与双行深色页脚（作者/小节/机构 + 题目/子小节/页码）
- `circles` 圆形列表与目录编号、标题横幅封面、`Thanks!` 尾页

本次演进目标：
1. **三端目录分离与独立可用**：`latex/`、`typst/`、`pptx/` 三个目录彼此独立，用户可单独拷贝任一目录直接使用（例如直接将 `latex/` 上传 Overleaf，或单独使用 `typst/` / `pptx/`）。
2. **视觉与交互语义一致**：三端在色彩层次、页面骨架、组件样式、画幅切换与 Logo 配置上保持统一体验。
3. **多主题色与多深度档位**：支持 7 种基础学术色系（蓝、红、紫、黑、棕、绿、青）× 3 档深浅（`light` / `standard` / `deep`）及自定义十六进制色，并自动派生 `100% / 75% / 50%` 三层结构深度。
4. **灵活可选的学校/组织 Logo**：不设置路径时完全隐藏、零占位；配置后支持封面 7 种位置与正文 6 种位置自由组合，并支持为深色标题栏单独提供反白 Logo。

---

## 2. 仓库目录结构

```text
Mengmm-Beamer/
├── README.md                           # 项目总览、三端快速上手、配色表、Logo 与画幅指南
├── assets/
│   └── logos/
│       └── README.md                   # Logo 放置说明、推荐格式（PNG/SVG）与深浅底色建议
├── docs/
│   └── superpowers/
│       └── specs/
│           └── 2026-12-10-multi-format-mengmm-templates-design.md
├── latex/                              # LaTeX Beamer 实现（独立可上传 Overleaf）
│   ├── Mengmm.sty                      # 主题样式文件（多配色/深度 + 多位置 Logo API）
│   ├── new.tex                         # 精简起步模板（默认 16:9，含 4:3/配色/Logo 注释示例）
│   ├── slide.tex                       # 完整功能演示（与原示例对齐并补充主题/Logo 展示）
│   ├── ref.bib                         # 参考文献示例
│   ├── new.pdf                         # 保留原有编译预览
│   ├── slide.pdf                       # 保留原有编译预览
│   ├── docs/
│   │   ├── beamer_en.pdf               # 原根目录 Beamer 官方文档归档
│   │   └── beamer_zh.pdf
│   └── README.md                       # LaTeX 专项使用说明
├── typst/                              # 纯原生零外部依赖 Typst 实现
│   ├── mengmm.typ                      # 主题核心库（纯原生 context/query/metadata）
│   ├── new.typ                         # 精简起步模板
│   ├── slide.typ                       # 完整功能演示（对齐 latex/slide.tex）
│   ├── ref.bib                         # 参考文献示例
│   └── README.md                       # Typst 专项使用说明
└── pptx/                               # PowerPoint 模板与 Python 生成器
    ├── themes.py                       # 统一配色与三层深度派生引擎
    ├── layouts.py                      # 画幅几何、页面骨架、Logo 定位与各类组件渲染
    ├── generate_mengmm.py              # CLI + JSON 配置入口（支持 starter / demo 模式）
    ├── config.example.json             # 完整配置示例
    ├── requirements.txt                # python-pptx>=1.0.0, Pillow>=10.0.0
    ├── mengmm_16x9.pptx                # 预生成 16:9 即用模板（默认 blue / standard）
    ├── mengmm_4x3.pptx                 # 预生成 4:3 即用模板（默认 blue / standard）
    ├── tests/
    │   └── test_pptx_generator.py      # 自动化单元测试套件
    └── README.md                       # PPTX 专项使用说明
```

---

## 3. 统一视觉与配色规范

### 3.1 画幅比例

| 选项值 | LaTeX | Typst | PPTX |
| :--- | :--- | :--- | :--- |
| `16-9`（默认） | `\documentclass[aspectratio=169]{beamer}` (`160mm × 90mm`) | `aspect-ratio: "16-9"` (`25.4cm × 14.2875cm`) | `--aspect-ratio 16-9` (`13.333 × 7.5 in`) |
| `4-3` | `\documentclass{beamer}` (`128mm × 96mm`) | `aspect-ratio: "4-3"` (`19.05cm × 14.2875cm`) | `--aspect-ratio 4-3` (`10.0 × 7.5 in`) |

注：Typst 与 PPTX 在切换 `16-9` 与 `4-3` 时均保持页面高度恒定，保证字号、顶栏/页脚高度与垂直留白在两种比例下完全一致。

### 3.2 多主题色 × 多深度档位色表

每个主题选定主色 `primary` 后，三端均统一按以下规则派生三层结构深度：
- `primary`（100%）：页标题栏背景、封面横幅背景、页脚第一行背景、`block` 标题背景、结构色（项目符号、目录圆圈、`exampleblock` 标题文字）。
- `secondary`（75% `primary` + 25% `#000000`）：次级装饰与阴影过渡。
- `dark`（50% `primary` + 50% `#000000`）：顶部 `smoothbars` 导航栏背景、页脚第二行背景。
- `tint`（10% `primary` + 90% `#FFFFFF`）：`block` 内容区极浅底色（在 Typst / PPTX 中增强层次，保持干净学术风）。

7 大基础色系 × 3 档深度完整 Hex 色表（三端硬编码一致）：

| `theme` | `light`（明快） | `standard`（标准，默认） | `deep`（深沉） |
| :--- | :--- | :--- | :--- |
| `blue`（默认） | `#2B4C8C` | `#191970` | `#0F144A` |
| `red` | `#B3261E` | `#8C1515` | `#5E0D0D` |
| `purple` | `#82318E` | `#660874` | `#43054D` |
| `black` | `#454545` | `#262626` | `#141414` |
| `brown` | `#7C4D2B` | `#5C3317` | `#3D210E` |
| `green` | `#2E6F5E` | `#1B4D3E` | `#103227` |
| `teal` | `#1D6F82` | `#0F4C5C` | `#09313C` |

**自定义色覆盖**：允许传入任意 6 位 Hex 颜色（如 `#2C3E50`），传入后优先级高于 `theme` + `depth`，并同样自动按 `100% / 75% / 50%` 派生结构色。

### 3.3 页面骨架

1. **顶部导航栏（`smoothbars`）**：全宽 `dark` 背景，底部带微弱阴影；横向等距排列所有 `section` 名称（当前节纯白高亮，其余半透明灰白），每节名称正下方单行排列该节所含页面的圆点（当前页实心白圆，其余空心白圆）。
2. **页标题栏**：全宽 `primary` 背景 + 底部细微阴影，左对齐白色大号标题；当 `content_logo_pos == header-right` 且配置了 Logo 时，右侧垂直居中显示 Logo。
3. **双行页脚**：
   - 第一行（`primary` 背景，白字）：左 `short-author`，中 `N. subsection`（处于小节内时显示），右 `short-institute`。
   - 第二行（`dark` 背景，白字）：左 `short-title`，中 `a. subsubsection`（处于子小节内时显示），右 `当前页 / 总页数`（分隔符默认 `/` 可配置）。
4. **封面页**：横向留边距的 `primary` 标题横幅（居中白字主标题 + 副标题），下方居中显示作者、机构、日期；支持 7 种可选 Logo 位置。
5. **目录页**：主题色实心圆形白字编号（`① ② ③ ...`）+ 章节名称。
6. **尾页**：页面中央斜体/手写风格 `Thanks!`。

---

## 4. 可选 Logo 配置规范（三端统一语义）

| 配置项 | 默认值 | 说明 |
| :--- | :--- | :--- |
| `logo` | 空 / `none` | 主 Logo 图片路径（PNG/JPG/PDF/SVG，按各端支持格式）；为空时完全隐藏，零额外占位 |
| `header_logo` | 空 / `none` | 正文深色标题栏（`header-right`）专用反白 Logo；为空时自动回退使用 `logo` |
| `cover_logo_pos` | `bottom-center` | 封面页位置：`bottom-center` \| `top-center` \| `top-left` \| `top-right` \| `bottom-left` \| `bottom-right` \| `none` |
| `content_logo_pos` | `header-right` | 正文页位置：`header-right` \| `top-right` \| `bottom-right` \| `bottom-left` \| `watermark` \| `none` |
| `cover_logo_height` | `1.2cm`（PPTX `0.55in`） | 封面 Logo 显示高度，宽度按原图纵横比自动计算 |
| `content_logo_height` | `0.65cm`（PPTX `0.36in`） | 正文 Logo 显示高度（`watermark` 模式下作为水印高度时自动放大至内容区高度的 ~55% 或遵循独立缩放） |
| `watermark_opacity` | `0.08` | `content_logo_pos == watermark` 时的不透明度（范围 `0.0` ~ `1.0`，建议 `0.05` ~ `0.15`） |

**行为约定**：
- 未配置 `logo` 且未配置 `header_logo` 时，无论位置参数为何值，均不渲染任何图片或占位框。
- 封面页不渲染正文页 Logo（两者完全解耦），尾页默认不叠加 `header-right` 标题栏 Logo（无标题栏），但可按正文背景规则选择是否展示角标/水印（设计上尾页默认保持简洁纯净，不显示正文角标/水印）。
- 当指定了不存在的文件路径时：PPTX 生成器明确报错并提示路径；LaTeX 与 Typst 按编译器标准报错提示文件缺失。

---

## 5. 各端模块详细设计

### 5.1 `latex/Mengmm.sty`

- **向后兼容**：`\usepackage{Mengmm}` 无选项加载时，默认 `theme=blue, depth=standard` 且不显示 Logo，与原版完全一致。
- **选项与配置接口**：
  - 支持包选项：`\usepackage[theme=red, depth=deep]{Mengmm}`
  - 支持键值配置宏：`\mengmmsetup{theme=..., depth=..., custom-color=..., logo=..., header-logo=..., cover-logo-pos=..., content-logo-pos=..., cover-logo-height=..., content-logo-height=..., watermark-opacity=...}`，基于 Beamer 已加载的 `pgfkeys` 实现。
- **配色实现**：
  - 通过 `\definecolor{Mengmm}{HTML}{...}` 按 `(theme, depth)` 查表设置主色，或用 `custom-color`（6 位十六进制，无 `#`）覆盖；修正原文件 `#82318E` 错误注释。
  - 所有 Beamer 颜色模板（`palette primary/secondary/tertiary/quaternary`、`footline`、`frametitle`、`title`、`block title`、`block title example`、`structure`、`sidebar`）均自动继承 `Mengmm` 及其 `!75!black`、`!50!black` 派生色。
- **Logo 定位实现**：
  - 封面识别：重写 `title page` 模板并在内部标记 `\mengmm@istitletrue`，或提供 `\mengmmtitleframe`（常规 `\begin{frame}\titlepage\end{frame}` 同样自动生效）。
  - `cover-logo-pos`：`top-center` 与 `bottom-center` 直接排在 `title page` 模板中；`top-left` / `top-right` / `bottom-left` / `bottom-right` 通过 Beamer `background` 模板中的单遍 `tikzpicture`（画布坐标系 `(0,0)` 至 `(\paperwidth,\paperheight)`，无需两次编译）精确定位。
  - `content-logo-pos`：
    - `header-right`：自定义 `frametitle` 模板，左侧放置 `\insertframetitle`（带可选副标题），右侧 `\hfill` 放置垂直居中的 `\includegraphics[height=\mengmm@contentlogoheight]{...}`。
    - `top-right` / `bottom-right` / `bottom-left`：在 `background` 模板中非封面、非尾页时按安全边距（避开顶栏、标题栏与双行页脚）放置。
    - `watermark`：在 `background` 模板中通过单遍 `tikzpicture` 节点的 `opacity=\mengmm@watermarkopacity` 在页面视觉中心放置半透明水印。
- **文档与示例**：
  - `latex/new.tex`：精简起步模板，默认 `aspectratio=169`，含注释说明 4:3、配色切换和 Logo 配置。
  - `latex/slide.tex`：保留并整理原有完整示例（补回封面页，默认 `aspectratio=169`，兼容 XeLaTeX）。
  - 原 `beamer_en.pdf` / `beamer_zh.pdf` 移至 `latex/docs/`。

### 5.2 `typst/mengmm.typ`

- **技术路线**：纯原生 Typst（`>= 0.12`），**零第三方包依赖**，完全支持离线编译与 Typst Web App。
- **核心架构**：
  - **状态与元数据驱动**：
    - `#section(title)`、`#subsection(title)`、`#subsubsection(title)` 写入轻量 `metadata` 标记并更新对应计数器（进入新 `section` 时重置 `subsection` 与 `subsubsection`，进入新 `subsection` 时重置 `subsubsection`）。
    - `#slide(title: none, ...)[body]` 创建新页并写入 `(type: "slide", section: ..., subsection: ..., subsubsection: ..., page: ...)` 元数据。
  - **顶部 `smoothbars` 导航栏**：在 `page(header: context { ... })` 中通过 `query(<mengmm-section>)` 与 `query(<mengmm-slide>)` 实时收集所有章节与每节包含的幻灯片页码，水平渲染章节标题，并在每节下方单行绘制可点击跳转（`link(loc)`）的实心/空心小圆点。
  - **双行页脚**：在 `page(footer: context { ... })` 中查询当前页之前最近的 `subsection` / `subsubsection` 元数据，精确渲染第一行（作者 / `N. 小节` / 机构）与第二行（题目 / `a. 子小节` / `当前页 / 总页数`）。
  - **页面背景与 Logo**：在 `page(background: ...)` 中根据页面类型（封面 / 正文 / 尾页）与位置枚举值渲染角标或水印（水印通过背景图 + 半透明白色遮罩 `white.transparentize(...)` 纯原生实现）。
  - **公开函数 API**：
    - `mengmm-theme(...)`：全局 `#show` 入口，接收元信息、画幅、主题色/深度/自定义色、Logo 全套配置。
    - `title-slide()`：封面页。
    - `outline-slide(title: none)`：带圆形编号与跳转链接的目录页。
    - `section(name)` / `subsection(name)` / `subsubsection(name)`：结构层级。
    - `slide(title: none, subtitle: none, body)`：标准内容页（`header-right` Logo 渲染在标题栏右侧）。
    - `block-box(title: none, body)`：深色标题栏块（对应 Beamer `block`）。
    - `example-block(title: none, body)`：白底主题色标题块（对应 Beamer `exampleblock`）。
    - `cols(widths: auto, gutter: 1.2em, ..bodies)`：多栏排布。
    - `thanks-slide(text: "Thanks!")`：尾页。
- **示例文件**：
  - `typst/new.typ`：与 `latex/new.tex` 对齐的精简起步模板（封面 + 目录 + 示例页 + 尾页）。
  - `typst/slide.typ`：与 `latex/slide.tex` 对齐的完整演示示例（涵盖章节导航、列表、对比表格、数学公式、代码块、多栏布局、参考文献、尾页）。

### 5.3 `pptx/`（Python 生成器 + 预生成模板）

- **模块边界**：
  1. `pptx/themes.py`：
     - `THEMES: dict[str, dict[str, str]]`（7×3 色表，与 LaTeX/Typst 逐字一致）。
     - `ThemePalette` 数据类（`primary`, `secondary`, `dark`, `tint`, `text`, `muted`, `white`）与 `resolve_palette(theme, depth, custom_color)` 函数。
  2. `pptx/layouts.py`：
     - `SlideGeometry` 数据类：封装 `16-9` (`13.333 × 7.5 in`) 与 `4-3` (`10.0 × 7.5 in`) 的顶栏高度、标题栏高度、双行页脚高度、内容区安全边界与字号比例。
     - Slide Master / Slide Layout 主题化：定制母版配色与版式（Cover、Content、Blank），便于用户在 PowerPoint / WPS / Keynote 中直接新增页面。
     - 渲染函数：
       - `draw_smoothbars_header(slide, geom, palette, sections, current_section_idx, current_slide_in_section)`
       - `draw_frametitle(slide, geom, palette, title, logo_spec)`
       - `draw_footline(slide, geom, palette, meta, subsection, subsubsection, page_num, total_pages)`
       - `place_logo(slide, geom, img_path, position, height_in, opacity, is_cover)`：使用 Pillow 读取图片像素尺寸（等比缩放），当 `position == "watermark"` 时通过 lxml 给 DrawingML `<a:blip>` 注入 `<a:alphaModFix amt="..."/>` 实现原生透明度。
       - 页面构建器：封面页、目录页、要点列表页、对比表格页、示例块/公式/代码展示页、双栏分栏页、`Thanks!` 尾页。
  3. `pptx/generate_mengmm.py`：
     - 支持 `--config <json>` 及全套命令行参数（CLI 参数覆盖 JSON 配置）。
     - 支持 `--mode demo`（完整模板展示页，用于生成 `mengmm_16x9.pptx` / `mengmm_4x3.pptx`）与 `--mode starter`（精简 4 页起步模板）。
     - 参数校验：对非法 `theme` / `depth` / `aspect-ratio` / `cover-logo-pos` / `content-logo-pos` / 无效 Hex / 不存在的 Logo 路径给出清晰中文错误信息并以非零码退出。
- **预生成产物**：
  - `pptx/mengmm_16x9.pptx`（`blue` / `standard` / `16-9` / `demo`）
  - `pptx/mengmm_4x3.pptx`（`blue` / `standard` / `4-3` / `demo`）

---

## 6. 验证与测试策略

1. **PPTX 自动化测试（`pptx/tests/test_pptx_generator.py`）**：
   - 校验 7 色系 × 3 深度全部主色与派生色（`75%` / `50%`）计算正确，及自定义 Hex 解析与错误拦截。
   - 校验 `16-9` 与 `4-3` 生成文件的页面尺寸与安全边界无越界。
   - 使用测试期临时生成的 PNG 图片，遍历验证全部 **7 种封面 Logo 位置** 与 **6 种正文 Logo 位置**（含 `watermark` XML 中 `<a:alphaModFix>` 节点验证）。
   - 验证不传 Logo 时零图片元素生成。
   - 验证预生成的 `mengmm_16x9.pptx` 和 `mengmm_4x3.pptx` 可被 `python-pptx` 正常读取且页码总数一致。
2. **Typst 实测编译与视觉核对**：
   - 安装轻量 `typst` CLI（`brew install typst`）。
   - 编译 `typst/new.typ` 与 `typst/slide.typ` 为临时 PDF，并验证切换不同 `theme`/`depth`/`aspect-ratio` 及多种 Logo 位置均可零警告/零错误编译。
   - 使用 macOS PDFKit 将编译后的 Typst PDF 渲染为 PNG，逐页检查顶栏 `smoothbars`、标题栏、双行页脚、圆形目录、块组件及 Logo 位置是否与原 `slide.pdf` 风格高度一致。
3. **LaTeX 静态审查与一致性核对**：
   - 检查 `Mengmm.sty`、`new.tex`、`slide.tex` 中所有 7×3 色表值与 Typst / PPTX 完全一致。
   - 检查所有宏定义、括号配对、`\makeatletter`/`\makeatother`、Beamer 模板名、XeLaTeX/Overleaf 兼容性。
   - 确认原仓库历史文件完整归档至 `latex/` 且无遗漏。
