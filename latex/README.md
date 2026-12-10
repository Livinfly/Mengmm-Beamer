# Mengmm LaTeX Beamer 模板

本目录为独立可用的 LaTeX Beamer 模板，可直接上传至 **Overleaf**（请将编译器改为 **XeLaTeX**）或本地使用 `xelatex` 编译。

## 文件说明

- `Mengmm.sty`：核心主题文件（`smoothbars` + `circles` + 双行页脚 + 7×3 主题色 + 多位置可选 Logo）
- `new.tex`：精简空白起步模板（推荐新演示直接从此文件改起）
- `slide.tex`：完整功能展示示例（含目录、表格、公式、代码块、参考文献、尾页）
- `ref.bib`：参考文献示例
- `docs/beamer_en.pdf`、`docs/beamer_zh.pdf`：Beamer 官方文档参考

## 快速使用

### 1. 画幅切换
```latex
\documentclass[aspectratio=169]{beamer} % 默认 16:9 宽屏
% \documentclass{beamer}                % 切换 4:3 经典比例
```

### 2. 主题色与深度切换
支持 7 个色系（`blue` / `red` / `purple` / `black` / `brown` / `green` / `teal`）× 3 个深度档位（`light` / `standard` / `deep`），以及任意 6 位十六进制 `custom-color`（不带 `#`）：

```latex
% 方式一：包选项指定
\usepackage[theme=red, depth=deep]{Mengmm}

% 方式二：随时通过 \mengmmsetup 配置
\mengmmsetup{
  theme=green,
  depth=standard,
  % custom-color=2C3E50,
}
```

### 3. 可选学校 / 组织 Logo
```latex
\mengmmsetup{
  logo=../assets/logos/school.png,               % 主 Logo（留空则完全隐藏）
  header-logo=../assets/logos/school_white.png,  % 深色标题栏反白 Logo（可选）
  cover-logo-pos=bottom-center,                  % bottom-center|top-center|top-left|top-right|bottom-left|bottom-right|none
  content-logo-pos=header-right,                 % header-right|top-right|bottom-right|bottom-left|watermark|none
  cover-logo-height=1.2cm,
  content-logo-height=0.65cm,
  watermark-opacity=0.08,
}
```

- 推荐使用 `\mengmmtitleframe` 生成封面页、`\mengmmthanksframe` 生成尾页，以确保封面四角 Logo 与正文角标/水印互不干扰。
- 原有 `\usepackage{Mengmm}` 无参数写法保持 100% 向后兼容。
