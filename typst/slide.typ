#import "mengmm.typ": *

#show: mengmm-theme.with(
  title: "题目",
  subtitle: "副标题",
  author: "作者",
  institute: "机构",
  date: datetime.today().display("[year]年[month]月[day]日"),
  aspect-ratio: "16-9",             // 可切换 "4-3"
  theme: "blue",                    // blue | red | purple | black | brown | green | teal
  depth: "standard",                // light | standard | deep
  // custom-color: rgb("#2C3E50"),
  // logo: "../assets/logos/pku_logo.svg",
  // header-logo: "../assets/logos/pku_logo_white.svg",
  // cover-logo-pos: "bottom-center",
  // content-logo-pos: "header-right",
)

#title-slide()

#outline-slide()

#section("课题背景")

#slide(title: "用 Typst 做学术幻灯片？")[
  - 与 `Mengmm-Beamer` 保持 100% 统一视觉：午夜蓝体系、顶部 `smoothbars` 圆点导航、双行页脚
  - 毫秒级增量编译，实时预览无需等待漫长 LaTeX 编译链
  - 纯原生零外部包依赖，本地 CLI 与 Typst Web App 均可离线直接编译
  - 支持与 `latex/`、`pptx/` 完全一致的 7 色系 × 3 深度切换与多位置可选 Logo
]

#section("研究现状")

#subsection("模板体系演进")

#slide(title: "Mengmm 多格式模板矩阵")[
  - `latex/`：经典 XeLaTeX Beamer 模板，兼容 Overleaf，原汁原味学术排版
  - `typst/`：零依赖现代排版引擎复刻，语法简洁、编译飞快
  - `pptx/`：附带预生成 `.pptx` 母版与 Python 脚本生成器，方便与合作者共同修改
  - 源自 THU-Beamer-Theme @origin，现已扩展为三端统一开源演示套件
]

#section("研究内容")

#subsection("美化主题")

#subsubsection("配色与Logo扩展")

#slide(title: "多主题色与多位置 Logo 能力")[
  #cols(widths: (1fr, 1fr), gutter: 1.2em,
    block-box(title: "7 色系 × 3 深度档位")[
      - 色系：`blue`、`red`、`purple`、`black`、`brown`、`green`、`teal`
      - 深度：`light`（明快）、`standard`（标准）、`deep`（深沉）
      - 自动派生 `100% / 75% / 50%` 三层结构色，也支持 `custom-color`
    ],
    block-box(title: "学校 / 组织 Logo 位置")[
      - 封面 7 种：`bottom-center`、`top-center`、`top-left`、`top-right`、`bottom-left`、`bottom-right`、`none`
      - 正文 6 种：`header-right`、`top-right`、`bottom-right`、`bottom-left`、`watermark`、`none`
      - 可选 `header-logo` 单独指定深色标题栏反白校徽
    ]
  )
]

#subsection("排版能力举例")

#slide(title: "Why Typst / Beamer")[
  - 文本源码易于版本管理与协作，专注内容而非反复拖拽格式
  #v(0.3em)
  #align(center, table(
    columns: (auto, auto),
    inset: (x: 1.4em, y: 0.42em),
    align: center,
    stroke: (x, y) => (
      bottom: if y == 0 { 0.9pt + rgb("#191970") } else { none },
      right: if x == 0 { 0.6pt + rgb("#999999") } else { none },
    ),
    [*传统文字工具*], [*Typst / LaTeX*],
    [所见即所得，微调耗时], [内容与样式解耦，全局统一],
    [长文档与公式排版吃力], [原生高质量数学公式与交叉引用],
    [二进制文件难以 Diff], [纯文本源码，Git 友好稳定],
    [依赖商业办公套件], [自由免费，跨平台一致输出],
  ))
]

#slide(title: "数学公式排版举例")[
  #example-block(title: "无编号公式")[
    $ J(theta) = EE_(pi_theta)[G_t] = sum_(s in cal(S)) d^pi (s) V^pi (s) = sum_(s in cal(S)) d^pi (s) sum_(a in cal(A)) pi_theta (a | s) Q^pi (s, a) $
  ]
  #example-block(title: "对齐多行公式")[
    #set math.equation(numbering: "(1)")
    $ Q_"target" &= r + gamma Q^pi (s', pi_theta (s') + epsilon) \
      epsilon &~ "clip"(cal(N)(0, sigma), -c, c) $
  ]
]

#slide(title: "代码与列表并排展示")[
  #cols(widths: (1.15fr, 0.85fr), gutter: 1.2em,
    [
      ```typst
      - A
      - B
      - C
        - C-1

      + 巨佬
      + 大佬
      + 萌新
      ```
    ],
    [
      - A
      - B
      - C
        - C-1

      + 巨佬
      + 大佬
      + 萌新
    ]
  )
]

#slide(title: "三线表与交叉引用")[
  #cols(widths: (1.2fr, 0.8fr), gutter: 1.2em,
    [
      ```typst
      #figure(
        table(
          columns: 2,
          [编号], [含义],
          [1], [4.0],
          [2], [3.7],
        ),
        caption: [编号与含义],
      ) <tab-number>
      ```
    ],
    [
      #figure(
        table(
          columns: (3.5em, 5em),
          align: center,
          inset: 0.45em,
          stroke: (x, y) => (
            top: if y == 0 { 1.1pt } else if y == 1 { 0.6pt } else { none },
            bottom: if y == 2 { 1.1pt } else { none },
          ),
          [*编号*], [*含义*],
          [1], [4.0],
          [2], [3.7],
        ),
        caption: [编号与含义],
      ) <tab-number>
      #v(0.3em)
      具体数据请参见 @tab-number。
    ]
  )
]

#section("计划进度")

#slide(title: "项目推进计划")[
  - 一月：完成文献调研与竞品分析
  - 二月：统一 LaTeX / Typst / PPTX 三端视觉规范
  - 三、四月：完善多主题色与多位置 Logo 支持
  - 五月：撰写报告并完成终版答辩演示
]

#section("参考文献")

#slide(title: "参考文献")[
  #bibliography("ref.bib", title: none, style: "ieee")
]

#thanks-slide()
