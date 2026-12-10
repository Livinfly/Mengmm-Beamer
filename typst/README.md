# Mengmm Typst 模板

本目录提供与 `latex/` 视觉完全对齐的 **纯原生 Typst** 演示模板（零第三方包依赖，无需联网下载包，要求 Typst `>= 0.12`）。

## 文件说明

- `mengmm.typ`：核心主题模块（顶部 `smoothbars` 可点击章节小圆点、双行页脚、7×3 配色、多位置 Logo、块组件）
- `new.typ`：精简空白起步模板（推荐新演示直接复制此文件改起）
- `slide.typ`：完整功能演示示例（目录、分栏、表格、公式、代码、参考文献、尾页）
- `ref.bib`：参考文献示例

## 本地环境构建与编译

### 1. 安装 Typst CLI（轻量单文件，几秒完成）
- **macOS**：`brew install typst`
- **Windows**：`winget install Typst.Typst`（或 `scoop install typst`）
- **Linux**：`cargo install --locked typst-cli`，或从 [typst/typst Releases](https://github.com/typst/typst/releases) 直接下载预编译二进制
- **实时预览推荐**：在 VS Code / Cursor 中安装 **Tinymist Typst** 插件；或者直接上传至 [Typst Web App](https://typst.app/) 在线编辑。

验证安装：
```bash
typst --version
```

### 2. 编译与实时监听
在仓库根目录执行（使用 `--root .` 以便直接引用 `assets/logos/` 中的校徽图片）：

```bash
# 单次编译为 PDF
typst compile --root . typst/new.typ typst/new.pdf
typst compile --root . typst/slide.typ typst/slide.pdf

# 保存即自动重编译（实时预览）
typst watch --root . typst/new.typ typst/new.pdf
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
  subtitle: "基于 Mengmm Typst 主题",                   // 副标题 1（可选，显示在深色标题卡内）
  // subtitle2: "原论文作者（可选）",                   // 副标题 2~5（可选，依次显示在标题卡内，适合放论文作者、机构、链接等）
  // subtitle3: "原论文机构（可选）",
  // subtitle4: "arXiv / DOI / 项目页（可选）",
  // subtitle5: "课程编号 / 版本备注（可选）",
  author: "汇报人：张三",                               // 位于副标题信息之下、时间之上
  institute: "北京大学",                               // 可设为 none 隐藏
  aspect-ratio: "16-9",                                // "16-9"（默认）| "4-3"
  theme: "red",                                        // blue | red | purple | black | brown | green | teal
  depth: "standard",                                   // light | standard | deep
  // custom-color: rgb("#2C3E50"),                     // 可选自定义色
  // font: "Microsoft YaHei",                          // 可选正文字体（默认自动回退系统中文无衬线）
  // font-size: 13.5pt,                                // 可选正文字号（默认 13.5pt）
  logo: "../assets/logos/pku_logo.svg",                // 主 Logo（留空或 none 则隐藏）
  header-logo: "../assets/logos/pku_logo_white.svg",   // 深色标题栏专用反白 Logo（可选）
  cover-logo-pos: "bottom-center",                     // bottom-center|top-center|top-left|top-right|bottom-left|bottom-right|none
  content-logo-pos: "header-right",                    // header-right|top-right|bottom-right|bottom-left|watermark|none
  cover-logo-height: 1.2cm,
  content-logo-height: 0.68cm,
  watermark-opacity: 0.08,
)
```
