# 学校 / 组织 Logo 放置指南

可将你的学校校徽或组织 Logo 图片放在本目录下（或项目任意位置），然后在各模板中填入相对路径即可启用。**未配置 Logo 路径时，三套模板均自动隐藏 Logo，不留任何占位符。**

## 内置示例 Logo

仓库已内置 **北京大学（PKU）校徽** 示例（1917 年鲁迅设计瓦当造型，源自 Wikimedia Commons 公有领域矢量版本），三端格式齐全，可直接测试或替换：

| 文件 | 适用场景 | 推荐模板 |
| :--- | :--- | :--- |
| `pku_logo.svg` / `pku_logo_white.svg` | 矢量原版 / 深色标题栏反白版 | `typst/` |
| `pku_logo.pdf` / `pku_logo_white.pdf` | 矢量原版 / 深色标题栏反白版 | `latex/`（XeLaTeX / pdfLaTeX） |
| `pku_logo.png` / `pku_logo_white.png` | 1024×1024 透明底高清 PNG | `pptx/`（也兼容 `latex/` 与 `typst/`） |

## 推荐文件格式

| 模板 | 推荐格式 | 说明 |
| :--- | :--- | :--- |
| `latex/` | `.pdf`、`.png`、`.eps` | 矢量 `.pdf` 最清晰；XeLaTeX 原生支持透明 `.png` |
| `typst/` | `.svg`、`.png` | 矢量 `.svg` 与高清透明 `.png` 均原生支持 |
| `pptx/` | `.png`（推荐）、`.jpg` | 推荐使用透明背景的高清 `.png`（高度 `>= 300px`） |

## 深浅底色建议

- `logo`（主 Logo）：用于**白色背景**位置（封面页、`top-right`、`bottom-right`、`bottom-left`、`watermark`），建议使用常规彩色或深色透明底 Logo。
- `header_logo`（可选反白 Logo）：当正文位置设为默认的 `header-right`（深色页标题栏右侧）时，提供纯白/浅色版 Logo 视觉对比更清晰；**不填时会自动复用 `logo`**。
