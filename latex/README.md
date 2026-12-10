# Mengmm LaTeX Beamer 模板

本目录为独立可用的 LaTeX Beamer 模板，可直接上传至 **Overleaf**（编译器选 **XeLaTeX**）或在本地通过 `xelatex` / `latexmk` 编译。

## 文件说明

- `Mengmm.sty`：核心主题文件（`smoothbars` + `circles` + 双行页脚 + 7×3 主题色 + 多位置可选 Logo）
- `new.tex`：精简空白起步模板（推荐新演示直接复制此文件改起）
- `slide.tex`：完整功能展示示例（含目录、表格、公式、代码块、参考文献、尾页）
- `ref.bib`：参考文献示例
- `docs/beamer_en.pdf`、`docs/beamer_zh.pdf`：Beamer 官方文档参考

## 本地环境构建与编译

### 1. 安装 TeX 发行版（需含 XeLaTeX 与中文 ctex 支持）
- **macOS**：`brew install --cask mactex`（完整版，约 4GB）或 `brew install --cask mactex-no-gui`
- **Ubuntu / Debian**：
  ```bash
  sudo apt update && sudo apt install texlive-xetex texlive-lang-chinese texlive-latex-extra latexmk
  ```
- **Windows**：下载安装 [TeX Live](https://tug.org/texlive/) 或 [MiKTeX](https://miktex.org/)
- **免安装云端方案**：将 `latex/` 目录直接打包上传到 **Overleaf**，在左上角 **Menu → Compiler** 中选择 **XeLaTeX**。

### 2. 本地编译命令
```bash
cd latex

# 推荐：使用 latexmk 自动处理多次编译与参考文献
latexmk -xelatex new.tex
latexmk -xelatex slide.tex

# 或手动调用 xelatex（需编译 2 次以生成正确目录和总页数）
xelatex new.tex && xelatex new.tex

# 清理中间临时文件
latexmk -c
```

## 快速定制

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
  logo=../assets/logos/pku_logo.pdf,               % 主 Logo（留空则完全隐藏）
  header-logo=../assets/logos/pku_logo_white.pdf,  % 深色标题栏反白 Logo（可选）
  cover-logo-pos=bottom-center,                    % bottom-center|top-center|top-left|top-right|bottom-left|bottom-right|none
  content-logo-pos=header-right,                   % header-right|top-right|bottom-right|bottom-left|watermark|none
  cover-logo-height=1.2cm,
  content-logo-height=0.65cm,
  watermark-opacity=0.08,
}
```

- 推荐使用 `\mengmmtitleframe` 生成封面页、`\mengmmthanksframe` 生成尾页，以确保封面四角 Logo 与正文角标/水印互不干扰。
- 原有 `\usepackage{Mengmm}` 无参数写法保持 100% 向后兼容。
