# Mengmm Typst 模板

本目录提供与 `latex/` 视觉完全对齐的 **纯原生 Typst** 演示模板（零第三方包依赖，无需联网下载包，要求 Typst `>= 0.12`）。

## 文件说明

- `mengmm.typ`：核心主题模块（顶部 `smoothbars` 可点击章节小圆点、双行页脚、7×3 配色、多位置 Logo、块组件）
- `new.typ`：精简空白起步模板
- `slide.typ`：完整功能演示示例（目录、分栏、表格、公式、代码、参考文献、尾页）
- `ref.bib`：参考文献示例

## 编译命令

在仓库根目录执行（使用 `--root .` 以便引用 `../assets/logos/` 中的图片）：

```bash
typst compile --root . typst/new.typ typst/new.pdf
typst compile --root . typst/slide.typ typst/slide.pdf
```

若仅单独拷贝 `typst/` 目录且 Logo 放在 `typst/` 内，直接运行：

```bash
typst compile new.typ
```

## 主题色、画幅与 Logo 配置

```typst
#import "mengmm.typ": *

#show: mengmm-theme.with(
  title: "我的学术报告",
  subtitle: "基于 Mengmm Typst 主题",
  author: "作者",
  institute: "某某大学",
  aspect-ratio: "16-9",                           // "16-9"（默认）| "4-3"
  theme: "red",                                   // blue | red | purple | black | brown | green | teal
  depth: "deep",                                  // light | standard | deep
  // custom-color: rgb("#2C3E50"),                // 可选自定义色
  logo: "../assets/logos/school.png",             // 主 Logo（留空或 none 则隐藏）
  header-logo: "../assets/logos/school_white.png",// 深色标题栏专用反白 Logo（可选）
  cover-logo-pos: "bottom-center",                // bottom-center|top-center|top-left|top-right|bottom-left|bottom-right|none
  content-logo-pos: "header-right",               // header-right|top-right|bottom-right|bottom-left|watermark|none
  cover-logo-height: 1.2cm,
  content-logo-height: 0.68cm,
  watermark-opacity: 0.08,
)
```
