# Mengmm PowerPoint (PPTX) 模板

本目录同时提供 **开箱即用的预生成 `.pptx` 模板** 与 **Python 命令行生成器**（支持一键切换 7×3 主题色、16:9 / 4:3 画幅及多位置学校/组织 Logo）。

## 文件说明

- `mengmm_16x9.pptx`：预生成的 **16:9 宽屏** 即用模板（默认 `blue / standard` 午夜蓝，直接用 PowerPoint / WPS / Keynote 打开编辑）
- `mengmm_4x3.pptx`：预生成的 **4:3 经典比例** 即用模板
- `generate_mengmm.py`：命令行生成器（支持 CLI 参数与 `--config` JSON 配置）
- `themes.py` / `layouts.py`：配色引擎与页面布局渲染模块
- `config.example.json`：完整主题/元信息配置示例
- `slides.example.json`：开箱即用的自定义页面 JSON 示例（覆盖 `bullets` / `two_column` / `table` / `figure` / `code` 与演讲者备注，复制修改即可一键生成）
- `requirements.txt`：依赖清单（`python-pptx`、`Pillow`）

## 直接使用

双击打开 `mengmm_16x9.pptx` 或 `mengmm_4x3.pptx` 即可开始编辑。

## 使用脚本定制颜色、画幅与学校/组织 Logo

安装依赖（或使用 `uv run` 免全局安装）：

```bash
pip install -r requirements.txt
```

一键生成自定义模板：

```bash
# 示例 1：深红学术风 + 封面右上角校徽 + 正文标题栏反白校徽
python3 generate_mengmm.py \
  --title "学术报告标题" \
  --subtitle "副标题" \
  --author "张三" \
  --institute "某某大学" \
  --theme red --depth deep \
  --aspect-ratio 16-9 \
  --logo ../assets/logos/school.png \
  --header-logo ../assets/logos/school_white.png \
  --cover-logo-pos top-right \
  --content-logo-pos header-right \
  --output my_slides.pptx

# 示例 2：使用 JSON 配置文件或自定义页面内容 JSON（开箱即用，仓库根目录执行）
uv run --with python-pptx --with pillow python3 pptx/generate_mengmm.py \
  --theme red --depth standard \
  --logo assets/logos/pku_logo.png --header-logo assets/logos/pku_logo_white.png \
  --slides-json pptx/slides.example.json \
  --output my_deck.pptx

# 示例 3：通过 uv 免安装直接运行
uv run --with python-pptx --with pillow python3 generate_mengmm.py --theme green --depth standard --output green_slides.pptx
```

## 运行自动化测试

```bash
uv run --with python-pptx --with pillow --with pytest pytest tests/test_pptx_generator.py -v
```
