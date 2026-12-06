# 自用蓝金科技风PPT

一套用于中文竞赛答辩、项目展示和正式汇报的 Codex 技能。自带 13 页可编辑 PowerPoint 母稿，可直接从浅蓝白背景、蓝色曲面页眉和细金色点缀起稿。

[下载 PowerPoint 母稿](assets/reference.pptx) · [查看 13 页版式总览](assets/layouts-overview.jpg) · [阅读技能指令](SKILL.md)

![自用蓝金科技风PPT封面示例](assets/preview.png)

## 安装与使用

使用 Git 克隆到 Codex 的技能目录。

**Windows PowerShell**

```powershell
$codexDir = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $HOME '.codex' }
$skillDir = Join-Path $codexDir 'skills/artifact-template-ppt'
git clone https://github.com/hanwentong0624-bot/blue-gold-ppt-skill.git $skillDir
```

**macOS 或 Linux**

```bash
git clone https://github.com/hanwentong0624-bot/blue-gold-ppt-skill.git "${CODEX_HOME:-$HOME/.codex}/skills/artifact-template-ppt"
```

在 Codex 中输入下面的指令，并附上要使用的内容、现有 PPT 或图片。

```text
用 $artifact-template-ppt 把这份材料做成一套 6 分钟的浅色蓝金科技风答辩 PPT。
按听众和时长安排页数。保留原始证据和可编辑文字，交付前检查逐页放映效果。
```

已有同名技能时，可将仓库克隆到工作目录，在 Codex 中指明 `SKILL.md`，或保留现有安装并直接使用 [母稿](assets/reference.pptx)。没有 Codex 时，也可在 PowerPoint 内复制所需页面。

## 版式与检查

- **开场与收束** — 首尾页使用同一舞台底色和不同构图，可替换人物、场景或产品主图。
- **证据与实践** — 成长故事、引路人、视频连续画格、企业岗位、核心成果、团队协作和活动回顾都有对应版式。
- **规划与验证** — 岗位差距、原型验证、成长路线和动态调整强调可交付成果与复盘条件。
- **可编辑元素** — 文字、导航、标注、表格和多数版面形状可直接编辑。光效底图和场景示意是可替换图片。封面示例使用华文行楷，跨设备放映前可在 PowerPoint 中检查或更换字体。

版式细节见 [视觉系统](references/visual-system.md)，叙事、证据和投影检查见 [内容与交付](references/content-and-delivery.md)。公开母稿中的画格、工位、岗位和日期用于版式演示，实际答辩请替换为已核实的材料。

Windows 桌面 PowerPoint 用户可安装 `pywin32` 后运行下列命令，导出逐页预览并检查文本框边界。

```powershell
python -m pip install pywin32
python scripts/check_presentation.py assets/reference.pptx previews
```

## 许可

本仓库采用 [MIT License](LICENSE)。母稿配图和预览随该许可分发。字体使用本机安装版本。
