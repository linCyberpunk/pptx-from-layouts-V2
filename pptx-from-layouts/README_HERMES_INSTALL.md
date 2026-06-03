# Hermes 安装说明

这个包已经按 Hermes Agent 使用方式改好，可以直接放到：

```bash
/home/hermes/.hermes/skills/pptx-from-layouts
```

## 已做改动

- 默认母版已替换为新模板：`templates/tech-blue-3042.pptx`（来源：`3042超带感科技商务触摸动态PPT模板.pptx`）。
- 已移除旧的 `tech-solution.pptx` 默认模板路径和配置依赖。
- 默认配置为：`templates/tech-blue-3042-config.json`。
- 新增 `lib/auto_beautify_layout.py`，作为“自动美化布局兜底”层。
- `scripts/generate.py` 默认使用 3042 科技商务模板。
- `scripts/generate_pptx.py` 在模板布局不够丰富时，会自动渲染科技蓝商务风布局，而不是退化成白底项目符号页。
- 已增强 outline 解析，支持 `process-4`、`流程4`、`cards`、`卡片3`、`大观点` 等别名。
- 已保留模板 profiling 产物：`tech-blue-3042-profile.json`、`tech-blue-3042-digest.json`。

## 安装

```bash
cd /home/hermes/.hermes/skills
unzip pptx-from-layouts-hermes-3042-final.zip
chown -R hermes:hermes /home/hermes/.hermes/skills/pptx-from-layouts
find /home/hermes/.hermes/skills/pptx-from-layouts -type d -exec chmod 755 {} \;
find /home/hermes/.hermes/skills/pptx-from-layouts -type f -exec chmod 644 {} \;
chmod +x /home/hermes/.hermes/skills/pptx-from-layouts/scripts/*.py
chmod +x /home/hermes/.hermes/skills/pptx-from-layouts/scripts/hermes_self_test.sh
```

## 依赖

```bash
pip install -U python-pptx pillow lxml pyyaml "pydantic>=2"
```

Recommended offline/installable form:

```bash
pip install -r /home/hermes/.hermes/skills/pptx-from-layouts/requirements.txt
python -c "import pptx, PIL, lxml, yaml, pydantic; print('pptx-from-layouts deps ok')"
```

如果需要开启慢速视觉缩略图校验，再安装：

```bash
pip install -U pdf2image
```

同时系统需要 LibreOffice 和 poppler 工具。默认 Hermes 测试不会启用该慢速视觉渲染。

## 自测

Linux / Hermes：

```bash
/home/hermes/.hermes/skills/pptx-from-layouts/scripts/hermes_self_test.sh
```

Windows PowerShell：

```powershell
.\scripts\hermes_self_test.ps1
```

成功后会生成：

```text
/tmp/pptx-from-layouts-test-output.pptx
```

## 手动生成 PPT

Linux / Hermes 推荐使用 `python3`；Windows PowerShell 推荐使用 `py`。如果环境变量 `PYTHON` 已指向正确解释器，自测脚本会优先使用它。

```bash
SKILL_DIR=/home/hermes/.hermes/skills/pptx-from-layouts

python3 "$SKILL_DIR/scripts/generate.py" /tmp/test-outline.md \
  -o /tmp/test-tech-blue-3042.pptx \
  --config "$SKILL_DIR/templates/tech-blue-3042-config.json" \
  --validate
```

也可以显式指定模板：

```bash
python3 "$SKILL_DIR/scripts/generate.py" /tmp/test-outline.md \
  -o /tmp/test-tech-blue-3042.pptx \
  --template "$SKILL_DIR/templates/tech-blue-3042.pptx" \
  --config "$SKILL_DIR/templates/tech-blue-3042-config.json" \
  --validate
```

Windows PowerShell 示例：

```powershell
py scripts\generate.py .\outline.md `
  -o .\output.pptx `
  --template .\templates\enterprise-blue-20260530.pptx `
  --config .\templates\enterprise-blue-20260530-config.json `
  --validate
```

## 推荐 Visual 类型

- `hero-statement` / `大观点`
- `cards-3` / `cards-4` / `卡片3`
- `process-4-phase` / `process-4` / `流程4`
- `comparison-2` / `comparison-3`
- `timeline-horizontal`
- `table`

## 新增模板

```bash
SKILL_DIR=/home/hermes/.hermes/skills/pptx-from-layouts
cp 新模板.pptx "$SKILL_DIR/templates/operation-report.pptx"
python "$SKILL_DIR/scripts/profile.py" \
  "$SKILL_DIR/templates/operation-report.pptx" \
  --name operation-report \
  --output-dir "$SKILL_DIR/templates" \
  --generate-config
```

如果新模板的母版也比较泛化，可以参考 `tech-blue-3042-config.json` 中的 `auto_beautify` 配置开启自动美化兜底。

## 本轮优化说明

新版默认开启内容保护拆页：`generate.py` 会自动向底层生成器传递 `--split-overflow`。如需恢复旧行为，可加：

```bash
python scripts/generate.py outline.md -o output.pptx --no-split-overflow
```

3042 模板背景现在来自：

```text
templates/3042-backgrounds/*.jpg
```

这些背景是从 3042 模板清理占位文字后导出的静态背景，用于避免“全屏色块遮盖模板”的问题。

## 3042 Layout Density Fix

This version includes an additional readability pass:

- balanced card grids (`3+2`, `3+3`, `2+2`)
- process layouts that avoid very narrow five-column cards
- ordinary bullets rendered as spaced information cards
- four-bullet/page continuation logic
- table pages forced through the 3042 auto-beautify renderer
- no dynamic/animation generation
