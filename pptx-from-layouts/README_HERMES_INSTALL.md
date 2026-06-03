# Hermes 安装说明

当前版本是单模板 skill，只保留：

```text
templates/template1.pptx
```

## 安装

```bash
cd /home/hermes/.hermes/skills
unzip pptx-from-layouts.zip
chown -R hermes:hermes /home/hermes/.hermes/skills/pptx-from-layouts
find /home/hermes/.hermes/skills/pptx-from-layouts -type d -exec chmod 755 {} \;
find /home/hermes/.hermes/skills/pptx-from-layouts -type f -exec chmod 644 {} \;
chmod +x /home/hermes/.hermes/skills/pptx-from-layouts/scripts/*.py
chmod +x /home/hermes/.hermes/skills/pptx-from-layouts/scripts/hermes_self_test.sh
```

## 依赖

```bash
pip install -r /home/hermes/.hermes/skills/pptx-from-layouts/requirements.txt
python3 -c "import pptx, PIL, lxml, yaml, pydantic; print('pptx-from-layouts deps ok')"
```

## 抽取 template1 素材

首次安装或替换模板后运行：

```bash
SKILL_DIR=/home/hermes/.hermes/skills/pptx-from-layouts

python3 "$SKILL_DIR/scripts/extract_template_assets.py" \
  --template "$SKILL_DIR/templates/template1.pptx" \
  --output "$SKILL_DIR/assets/template1" \
  --force
```

这会生成：

```text
assets/template1/media/
assets/template1/motifs/
assets/template1/manifest.json
assets/template1/template1.config.json
```

后续 `scripts/generate.py` 不传 `--config` 时会自动使用该配置。

## 生成 PPT

```bash
SKILL_DIR=/home/hermes/.hermes/skills/pptx-from-layouts

python3 "$SKILL_DIR/scripts/generate.py" /tmp/test-outline.md \
  -o /tmp/output.pptx \
  --validate
```

Windows PowerShell：

```powershell
py scripts\generate.py .\outline.md `
  -o .\output.pptx `
  --validate
```

## 自测

Linux / Hermes：

```bash
/home/hermes/.hermes/skills/pptx-from-layouts/scripts/hermes_self_test.sh
```

Windows PowerShell：

```powershell
.\scripts\hermes_self_test.ps1
```
