# Mengmm PowerPoint (PPTX) 模板

本目录同时提供 **开箱即用的预生成 `.pptx` 模板** 与 **Python 命令行生成器**（支持一键切换 7×3 主题色、16:9 / 4:3 画幅、自定义页面 JSON 及多位置学校/组织 Logo）。

## 文件说明

- `mengmm_16x9.pptx`：预生成的 **16:9 宽屏** 即用模板（默认 `blue / standard` 午夜蓝，直接用 PowerPoint / WPS / Keynote 打开编辑）
- `mengmm_4x3.pptx`：预生成的 **4:3 经典比例** 即用模板
- `generate_mengmm.py`：命令行生成器（支持 CLI 参数、`--config` 与 `--slides-json`）
- `themes.py` / `layouts.py`：配色引擎与页面布局渲染模块
- `config.example.json`：完整主题/元信息配置示例
- `slides.example.json`：开箱即用的自定义页面 JSON 示例（覆盖 `bullets` / `two_column`（支持双卡片堆叠 `cards`）/ `three_column`（支持 `arrows` 流程箭头与 `bottom` 底部总结）/ `table`（支持表下 `items` 要点）/ `figure`（支持右侧 `blocks` 卡片组）/ `figure_top` / `dual_figure` / `code`、行内 `**加粗**` 与演讲者备注）
- 支持 `--subtitle2`~`--subtitle5`（多级封面副标题）、`--font`（如 `Microsoft YaHei`，同时写入拉丁与东亚 OOXML 字体绑定）、`--font-scale`（字号倍率 `0.6~2.0`）与 `--min-font-size`（正文最小字号下限，如 `24`）
- `requirements.txt`：依赖清单（`python-pptx`、`Pillow`）

## 本地环境构建与使用

### 方式 1：图形界面直接使用（零环境依赖）
直接双击打开 `mengmm_16x9.pptx` 或 `mengmm_4x3.pptx`，使用 PowerPoint / WPS / Keynote 修改内容即可。

### 方式 2：Python 脚本定制环境搭建（要求 Python `>= 3.10`）

- **推荐方式 A：使用 `uv`（免建虚拟环境、免全局安装包）**
  - 安装 `uv`：macOS 执行 `brew install uv`，Linux/macOS 通用 `curl -LsSf https://astral.sh/uv/install.sh | sh`，Windows `winget install astral-sh.uv`。
  - 直接运行（仓库根目录）：
    ```bash
    uv run --with python-pptx --with pillow python3 pptx/generate_mengmm.py \
      --theme red --depth standard \
      --logo assets/logos/pku_logo.png --header-logo assets/logos/pku_logo_white.png \
      --slides-json pptx/slides.example.json \
      --output my_deck.pptx
    ```

- **传统方式 B：使用 `venv` + `pip`**
  ```bash
  python3 -m venv .venv
  source .venv/bin/activate        # Windows PowerShell: .venv\Scripts\Activate.ps1
  pip install -r pptx/requirements.txt
  ```

## 常用生成命令示例

```bash
# 示例 1：深红学术风 + 封面右上角校徽 + 正文标题栏反白校徽（在 pptx/ 目录执行）
python3 generate_mengmm.py \
  --title "学术报告标题" \
  --subtitle "副标题" \
  --author "张三" \
  --institute "北京大学" \
  --theme red --depth standard \
  --aspect-ratio 16-9 \
  --logo ../assets/logos/pku_logo.png \
  --header-logo ../assets/logos/pku_logo_white.png \
  --cover-logo-pos top-right \
  --content-logo-pos header-right \
  --output my_slides.pptx

# 示例 2：从自定义 slides JSON 一键生成完整内容与原生演讲者备注（仓库根目录执行）
python3 pptx/generate_mengmm.py \
  --theme blue --depth standard \
  --slides-json pptx/slides.example.json \
  --output my_deck.pptx

# 示例 3：使用 JSON 配置文件
python3 generate_mengmm.py --config config.example.json
```

## 运行自动化测试

```bash
uv run --with python-pptx --with pillow --with pytest pytest pptx/tests/test_pptx_generator.py -v
```
