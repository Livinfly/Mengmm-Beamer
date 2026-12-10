#import "mengmm.typ": *

#show: mengmm-theme.with(
  title: "题目",
  subtitle: "副标题",
  author: "作者",
  institute: "机构",
  date: datetime.today().display("[year]年[month]月[day]日"),
  aspect-ratio: "16-9",             // 默认 16:9；改为 "4-3" 可切换 4:3
  theme: "blue",                    // blue | red | purple | black | brown | green | teal
  depth: "standard",                // light | standard | deep
  // custom-color: rgb("#2C3E50"),  // 可选：自定义主色，优先级高于 theme + depth
  // logo: "../assets/logos/pku_logo.svg",             // 可选：主 Logo（取消注释即可体验内置 PKU 校徽）
  // header-logo: "../assets/logos/pku_logo_white.svg",// 可选：深色标题栏反白 Logo
  // cover-logo-pos: "bottom-center",                // bottom-center|top-center|top-left|top-right|bottom-left|bottom-right|none
  // content-logo-pos: "header-right",               // header-right|top-right|bottom-right|bottom-left|watermark|none
  // cover-logo-height: 1.2cm,
  // content-logo-height: 0.68cm,
  // watermark-opacity: 0.08,
)

#title-slide()

#outline-slide(title: "目录")

#section("示例章节")

#subsection("快速开始")

#slide(title: "示例页面")[
  - 纯原生 Typst 实现，零第三方包依赖，离线开箱即用
  - 默认 16:9 宽屏与午夜蓝（`blue / standard`）主题，支持一键切换 7 色系 × 3 深度
  - 配置 `logo` 参数即可在封面与正文多位置显示学校或组织 Logo
]

#thanks-slide()
