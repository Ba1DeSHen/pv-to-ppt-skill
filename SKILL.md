---
name: pv-to-ppt-style
description: 从参考视频/PV 的平面视觉中真实蒸馏设计 DNA，生成海报级、可编辑的 PowerPoint 演示文稿并注入克制原生动画，最后做全量视觉 QA。Extract real graphic-design DNA from a reference video/PV, build poster-grade editable PowerPoint decks with restrained native animations, and run full visual QA. 触发词：从视频学习平面设计做 PPT、把 PV 风格做成 PPT、参考视频视觉风格转 PPT、海报级 PPT、美化 PPT、视频风格 PPT、video to ppt style、PV style PowerPoint、learn design from video、poster-grade ppt。
---

# PV 风格海报级 PPT 重构（pv-to-ppt-style）

把「看视频 → 拆视觉 → 做样板 → 铺全量 → 原生动画 → 视觉验收」固化成可重复执行的交付流程。

**核心原则：视觉由模型亲眼看，不靠自动取色盲猜；文字保持 PowerPoint 原生可编辑；装饰用 Pillow 高精渲染；动画克制、≤1.1s 收束。**

---

## 适用场景

- 用户给出参考视频/PV/宣传片，要求「照这个风格做 PPT」。
- 用户想要海报级排版、杂志感、新中式构成、机能风、极简画册风等强视觉演示。
- 用户已有文字大纲，需要显著提升现有 PPT 的高级感。
- 用户要求给 PPT 加不廉价的原生入场动画。

## 交付物

- 一份 `.pptx`：可编辑文字 + 高精装饰底图 + PowerPoint 原生动画。
- 一份 `visual-dna.md`：从参考视频提炼的色彩、构图、字体、材质规范。
- 一套 QA 图：全片 Contact Sheet、样板页预览、最终全量 QA Contact Sheet。
- 验收结论：逐页检查结果与已修复问题清单。

---

## 依赖与前置检查

| 能力 | 依赖 | 用途 |
| :--- | :--- | :--- |
| 抽帧拼图 | Python 3.9+、`opencv-python-headless`、`Pillow` | Contact Sheet |
| 装饰渲染 | `Pillow` | 回纹、圆裁、羽化、六边形、光晕 |
| PPT 构建 | `python-pptx` | 原生文字与形状 |
| 原生动画 | Windows + Microsoft PowerPoint + PowerShell | COM 注入动画与切换 |
| 视觉验收 | Windows PowerPoint + `pywin32` | 导出全部页面 PNG |

先运行 `python scripts/make_contact_sheets.py --help` 等命令确认环境可用；缺少依赖时先安装并在回复中说明。

---

## 五步黄金工作流（SOP）

### Step 1｜全片抽帧，亲眼看图

用 `scripts/make_contact_sheets.py` 给参考视频生成带时间戳的高清 Contact Sheet：

```bash
python scripts/make_contact_sheets.py \
  --video reference.mp4 \
  --out work/contact_sheets \
  --interval 2.0 --cols 4 --rows 4
```

执行要求：

1. 先看完整套 Contact Sheet，再按需用播放器/抽帧工具截取候选时间点的高清帧。
2. 由具备视觉能力的主模型**亲眼挑选 5~8 张平面神帧**（标题帧、转场帧、信息卡帧、章节帧、结尾帧），逐张放大细读。
3. 记录每张神帧的时间码与观察结果：主色、撞色关系、构图母题、字体气质、纹理、留白比例。
4. **禁止**只让脚本跑 K-Means / 自动配色后凭文本盲套；自动结果只能作为辅助校验。

> 方法论详见 `references/visual-distillation.md`。

### Step 2｜输出结构化视觉 DNA

参考 `references/visual-distillation.md`，在 `work/visual-dna.md` 写出可落地的规范，至少包含：

- **色彩系统**：1 个浅底、1 个暖底、1 个深底、2 个主视觉块色（必须形成撞色）、1 个金属点缀色、深字色、弱化水印色；标注 HEX 与使用比例。
- **撞色铁律**：哪两种颜色必须相邻出现，如何避免“土味纯红”“死黑死白”。
- **四层纵深**：氛围底 → 巨型字/圆盘 → 主内容 → 前景点睛，每层给出元素类型与占比。
- **构图母题**：四角拆字、窗景画框、错位双横带、叠层信息卡等，说明适用页面类型。
- **字体反差**：极细 × 极粗、衬线 × 无衬线 × 等宽；给出中文/英文回退字体。
- **材质纹样**：回纹、竖纹、颗粒、光晕等，限定低透明度与使用区域。
- **页面映射**：封面 / 目录 / 篇章 / 内容 / 流程信息图分别采用哪套母题。

视觉 DNA 必须来自你亲眼所见的帧，而不是对视频标题的刻板印象。

### Step 3｜先做 5 页核心样板并请用户拍板

先交付 5 页样板，**未获用户确认前不铺全量**：

| 样板页 | 类型 | 必须验证的视觉能力 |
| :--- | :--- | :--- |
| P1 | 封面 | 主视觉张力、四角拆字或巨标、撞色块、标题落点 |
| P2 | 目录 | 信息层级、极细×极粗反差、叠层色块或编号系统 |
| P3 | 篇章页 | 章节节奏、大圆盘/画框、留白与印章 |
| P4 | 内容页 | 图文/多卡排版、正文可读性、结论带 |
| P5 | 流程/信息图页 | 六边形蜂巢、时间轴、矩阵等结构化视觉 |

做法：

1. 用 `scripts/pil_visual_kit.py` 渲染高精装饰底图（回纹底块、月洞门圆裁、边缘羽化、双描边六边形、柔光晕）。
2. 用 `python-pptx` 叠加**原生可编辑文字与形状**，不要把正文烘焙进图片。
3. 装饰元素、底图、背景水印按命名协议命名：`BG_*`、`BG_WATERMARK_*`、`ANIM_TITLE_*`、`ANIM_CARD_<n>_*`、`ANIM_FOOTER_BAR_*`、`ANIM_SEAL_*`、`ANIM_WIPE_*`。
4. 导出样板 PNG 或 PDF，让用户确认风格方向与信息取舍后再进入全量。

> 版式细节、坐标与避坑见 `references/ppt-layout-recipes.md`。

### Step 4｜全量扩展 + 原生克制动画

1. 按确认后的视觉 DNA 与样板组件，扩展生成全部页面；新建页面复用同一套母题与坐标网格。
2. 重点优化纯文字页，使用“去枯燥四件套”：首词/关键数字高亮、右下角静态淡墨水印、底栏提要带、细标尺线与角标圆点。
3. 保持图文安全距，任何文字不得压住水印、图片主体或裁切边。
4. 命名约束：
   - 全屏底图与纯装饰：`BG_*`；巨型淡字水印：`BG_WATERMARK_*`（静态，不参与动画）。
   - 标题组：`ANIM_TITLE_*`；卡片组：`ANIM_CARD_<组号>_*`。
   - 底栏：`ANIM_FOOTER_BAR_*`；印章：`ANIM_SEAL_*`；需要擦除效果的元素：`ANIM_WIPE_*`。
5. 注入动画：

```powershell
pwsh -File scripts/inject_ppt_animations.ps1 `
  -InputPptx "work/deck-static.pptx" `
  -OutputPptx "work/deck-animated.pptx" `
  -HeroSlides @(1, 30) `
  -MaxEffectsPerSlide 18 `
  -PreviewDir "work/preview" `
  -PreviewSlides @(1, 2, 3, 4, 5)
```

规范：只使用 Fade / Wipe；标题 → 卡片 → 底栏/印章三梯队；组间 0.10s 阶梯；每页入场 ≤1.1s；每页最多 18 个前景动画；全程 `try/catch`，单页失败不中断。

> 动画规则与时间表见 `references/animation-guidelines.md`。

### Step 5｜全量视觉 QA，修到零硬伤再交付

用 `scripts/export_qa_sheets.py` 导出全部页面并拼成高清 QA Contact Sheet：

```bash
python scripts/export_qa_sheets.py \
  --pptx work/deck-animated.pptx \
  --out work/qa \
  --cols 2 --rows 5
```

主模型必须逐页视觉复验，严查：

- 孤行标点（行首出现 `，。；：、` 等）与 1~2 字孤行。
- 文字遮挡、文本框溢出、字距挤压、标题裁切。
- 水印压住正文、图片主体被裁、图片拉伸变形。
- 页码、页脚、角标错位或缺失。
- 对比度不足、撞色脏污、色块边缘锯齿。
- 动画命名缺失或 `BG_*` 被误加动画。

发现问题 → 修改生成脚本 → 重新生成 → 重新导出 QA，直到零硬伤。最终交付前在回复中给出：文件路径、页数、动画统计、QA 结论。

---

## 硬性红线

- **不烘焙正文**：除极少数装饰性拆字外，标题、正文、页码全部为 PowerPoint 原生可编辑文本。
- **不盲猜风格**：没有亲眼看神帧，不得直接生成全量。
- **不跳样板验收**：5 页样板未经确认不铺全量。
- **不滥用动画**：禁止弹跳、旋转、飞入、百叶窗等廉价效果；每页总入场 ≤1.1s。
- **不交带硬伤成品**：未做全量 QA 不得声称完成。
- **不泄露本机路径与业务专有内容**：脚本与文档保持参数化、通用化。

---

## 快速命令索引

```bash
# 1. 抽帧 Contact Sheet
python scripts/make_contact_sheets.py --help

# 2. 生成样板/全量（由你的生成脚本 import pil_visual_kit）
python scripts/pil_visual_kit.py --help

# 3. 注入原生动画（Windows PowerPoint）
powershell -ExecutionPolicy Bypass -File scripts/inject_ppt_animations.ps1 -Help

# 4. 全量 QA 导出
python scripts/export_qa_sheets.py --help
```
