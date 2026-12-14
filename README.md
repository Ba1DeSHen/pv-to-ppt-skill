# PV → PPT Style Skill

> 从参考视频/PV 的真实平面视觉出发，蒸馏设计 DNA，生成海报级可编辑 PPT，并注入克制原生动画与全量视觉 QA。
>
> Extract real graphic-design DNA from a reference video/PV, build poster-grade editable PowerPoint decks, inject restrained native animations, and run full visual QA.

[![License: MIT](https://img.shields.io/badge/License-MIT-c9a461.svg)](LICENSE)
[![Skill](https://img.shields.io/badge/Agent%20Skill-pv--to--ppt--style-b21d34.svg)](SKILL.md)

---

## 项目定位

这不是「套模板的 AI PPT 生成器」，而是一套**视觉驱动**的 Agent Skill：

1. 让具备视觉能力的主模型亲眼看参考视频的 Contact Sheet，挑选神帧。
2. 把视频里的平面设计语法拆成可执行的视觉 DNA。
3. 用 Pillow 渲染高精装饰底图，用 `python-pptx` 叠加原生可编辑文字。
4. 先交付 5 页样板确认方向，再铺全量。
5. 用 PowerPoint COM 注入克制原生动画。
6. 导出全部页面做视觉复验，修到零硬伤再交付。

支持任意视频视觉风格：新中式杂志构成、现代机能风、极简画册、编辑设计、潮牌海报、科技发布会视觉等。

---

## 为什么传统 AI PPT 显得廉价？

| 传统 AI PPT | 本 Skill |
| :--- | :--- |
| 默认模板 + 纯色块 + 系统字体 | 从参考视频蒸馏真实色板、字体反差与构图母题 |
| 自动取色盲套，颜色脏、比例失衡 | **主模型亲眼看神帧**，人工确认撞色铁律与四层纵深 |
| 文字和装饰混在一起，改不动 | Pillow 高精装饰 + **PowerPoint 原生可编辑文字** |
| 直接生成全量，风格跑偏才发现 | **5 页核心样板先行**，用户拍板后再扩展 |
| 廉价弹跳/飞入动画 | PowerPoint 原生 COM 动画，仅 Fade/Wipe，1.1s 内收束 |
| 交付前不看成品 | 全量 QA Contact Sheet，逐页视觉验收 |

### 4 大杀手锏

1. **真实视觉蒸馏**：Contact Sheet + 高清神帧细读，拒绝文本盲猜和机械 K-Means。
2. **可编辑的“海报级”**：装饰渲染到像素级，内容保持原生文本与形状，后续可改。
3. **克制高级的原生动画**：命名协议驱动三梯队阶梯入场，静态水印稳定不闪。
4. **闭环视觉 QA**：全量页面导出拼版，专查孤行、遮挡、裁切、压字等硬伤。

---

## 目录结构

```text
pv-to-ppt-skill/
├── SKILL.md                          # Skill 入口：5 步黄金工作流 SOP
├── README.md                         # 本说明
├── LICENSE                           # MIT License
├── .gitignore
├── references/
│   ├── visual-distillation.md        # 视频视觉蒸馏方法论
│   ├── ppt-layout-recipes.md         # 6 大海报级版式配方与避坑
│   └── animation-guidelines.md       # 原生动画命名协议与时间表
└── scripts/
    ├── make_contact_sheets.py        # 视频抽帧 → 带时间戳 Contact Sheet
    ├── pil_visual_kit.py             # Pillow 高精装饰渲染库
    ├── export_qa_sheets.py           # 全量 PPTX → 带页码角标 QA 拼版
    └── inject_ppt_animations.ps1     # PowerPoint COM 原生动画注入
```

---

## 一键安装

### 方式 A：通过 skills CLI

```bash
npx skills add <your-username>/pv-to-ppt-skill
```

把 `<your-username>` 替换为仓库所属账号。

### 方式 B：手动复制

将整个仓库复制到 Agent 的 Skill 目录，二选一：

```text
~/.gemini/config/skills/pv-to-ppt-skill/
~/.claude/skills/pv-to-ppt-skill/
```

Windows 示例（将 `<USER>` 换成你的用户名）：

```powershell
Copy-Item -Recurse . "$env:USERPROFILE\.claude\skills\pv-to-ppt-skill"
```

安装后确认 `SKILL.md` 位于 skill 根目录，且 `scripts/`、`references/` 同级。

---

## 快速开始

安装依赖：

```bash
python -m pip install python-pptx Pillow opencv-python-headless pywin32
```

### 示例 Prompt 1：完整视频风格 PPT

```text
用 pv-to-ppt-style 技能，参考我提供的这段品牌宣传片，
给「城市海洋文化展」做一份 20 页的 PPT。
先出 5 页样板给我确认，风格要通透、有冷暖撞色、杂志感，
不要模板味。确认后再铺全量并加克制的原生动画。

参考视频：./assets/reference.mp4
大纲：./outline.md
```

### 示例 Prompt 2：只美化现有 PPT

```text
把这份 deck.pptx 重构为海报级视觉风格，保留全部文字内容和可编辑性。
参考视频在 ./reference.mp4，先蒸馏视觉 DNA，再改 5 页样板给我看。
```

### 示例 Prompt 3：只加动画

```text
给 deck.pptx 注入克制的高级入场动画，标题先出、卡片阶梯出现、
底栏印章收尾，每页 1.1 秒内完成，不要弹跳飞入。
```

### 手动跑脚本

```bash
# 1) 视频抽帧拼版
python scripts/make_contact_sheets.py --video reference.mp4 --out work/sheets --interval 2.0 --cols 4 --rows 4

# 2) 查看装饰渲染库用法
python scripts/pil_visual_kit.py --help

# 3) 注入动画（Windows + PowerPoint）
powershell -ExecutionPolicy Bypass -File scripts/inject_ppt_animations.ps1 `
  -InputPptx work/deck-static.pptx `
  -OutputPptx work/deck-animated.pptx `
  -HeroSlides @(1, 20) `
  -PreviewDir work/preview `
  -PreviewSlides @(1, 2, 5)

# 4) 全量 QA 拼版
python scripts/export_qa_sheets.py --pptx work/deck-animated.pptx --out work/qa --cols 2 --rows 5
```

---

## 依赖环境

| 组件 | 版本/说明 | 必需性 |
| :--- | :--- | :--- |
| Python | 3.9+ | 必需 |
| `python-pptx` | 生成/读取 PPTX | 必需 |
| `Pillow` | 装饰渲染与拼版 | 必需 |
| `opencv-python-headless` | 视频抽帧 | 抽帧必需 |
| `pywin32` | 调用 PowerPoint COM 导出 QA 图 | Windows 导出必需 |
| Microsoft PowerPoint | Windows 桌面版，供 COM 动画与导出 | 动画/QA 必需 |
| PowerShell | Windows PowerShell 5.1+ 或 PowerShell 7 | 动画必需 |

> 非 Windows 环境仍可完成 Step 1~3 的抽帧、视觉蒸馏与静态 PPT 生成；原生动画与 COM 导出需在 Windows + PowerPoint 上执行，或改用等价导出流程。

---

## 命名协议速览

| 前缀 | 含义 | 是否参与动画 |
| :--- | :--- | :--- |
| `BG_*` | 底图、色块、圆盘、纹理等背景装饰 | 否 |
| `BG_WATERMARK_*` | 巨型淡字水印 | 否，保持静态 |
| `ANIM_TITLE_*` | 标题 / 副标题 / 标题装饰 | 是，第 1 梯队 |
| `ANIM_CARD_<n>_*` | 卡片组，`<n>` 为组号 | 是，第 2 梯队 |
| `ANIM_WIPE_*` | 需要 Wipe 擦除效果的元素 | 是，第 2 梯队 |
| `ANIM_FOOTER_BAR_*` | 底栏 / 结论带 | 是，第 3 梯队 |
| `ANIM_SEAL_*` | 印章 / 角标点睛 | 是，第 3 梯队 |

详细时间表见 `references/animation-guidelines.md`。

---

## License

[MIT](LICENSE) © 2026 pv-to-ppt-skill contributors
