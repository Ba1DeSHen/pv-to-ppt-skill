# PowerPoint 原生克制动画规范

> 目标：让页面像高级发布会/品牌片一样**安静地浮现**，而不是像廉价模板一样乱飞。
> 实现方式：Windows PowerPoint COM（PowerShell），不手写 PPTX 动画 XML。

---

## 1. 为什么用 PowerPoint COM，而不是手写动画 XML

PPTX 的动画定义位于 `ppt/slides/slideN.xml` 的 `<p:timing>` 节点，涉及大量嵌套的 `par` / `seq` / `cond` / `tn` / `spTgt` 结构，且与关系 ID、形状 ID、时间树强绑定。

手写 XML 的风险：

- 一个节点顺序或 ID 错误就会触发 PowerPoint“需要修复”提示。
- 不同 PowerPoint 版本对 timing 树解析不一致，动画可能不播放或整页卡死。
- 复杂阶梯时间需要手工计算 delay 与 trigger，维护成本高。
- 一旦用户在 PowerPoint 里增删形状，手写 XML 很容易失效。

COM 的优势：

- 调用 `MainSequence.AddEffect(shape, effectId, level, trigger)`，由 PowerPoint 自己生成合法 timing 树。
- 可直接设置 `Timing.Duration`、`Timing.TriggerDelayTime`。
- 能读写形状名称、遍历页面、另存文件、导出 PNG。
- 注入前可清空旧动画，保证脚本可重复运行（幂等）。

约束：

- 仅支持 Windows + 桌面版 Microsoft PowerPoint。
- 脚本用 `New-Object -ComObject PowerPoint.Application`；结束必须关闭并释放 COM 对象。
- 单页失败要 `try/catch` 记录并继续，最后统一汇报。

---

## 2. 命名协议（必须遵守）

注入脚本按形状名称决定动画角色与顺序。生成 PPT 时就要命名。

| 前缀 | 含义 | 动画行为 |
| :--- | :--- | :--- |
| `BG_*` | 全屏底图、色块、圆盘、纹理、光晕等背景装饰 | **跳过**，保持静态 |
| `BG_WATERMARK_*` | 巨型淡字/英文水印 | **跳过**，保持静态 |
| `ANIM_TITLE_*` | 主标题、副标题、标题装饰 | 第 1 梯队，Fade |
| `ANIM_CARD_<n>_*` | 卡片元素，`<n>` 为组号（1 开始） | 第 2 梯队，Fade；组内同步、组间阶梯 |
| `ANIM_WIPE_*` | 分隔线、色带、图片等适合擦除的元素 | 第 2 梯队，Wipe |
| `ANIM_FOOTER_BAR_*` | 底部结论带 / 页脚条 | 第 3 梯队，Fade |
| `ANIM_SEAL_*` | 印章、角标点睛 | 第 3 梯队，Fade |
| 包含 `PAGE` 的名称 | 页码 | **跳过** |

补充规则：

- 一个形状只能命中一个前缀；优先级：`BG_WATERMARK_` > `BG_` > `ANIM_TITLE_` > `ANIM_FOOTER_BAR_` > `ANIM_SEAL_` > `ANIM_CARD_` > `ANIM_WIPE_`。
- 宽 ≥ 900pt 的形状默认视为全屏背景，跳过（16:9 幻灯片宽 960pt）。
- 高 < 5pt 的极细线默认跳过，避免动画闪烁。
- 未命名的形状仅在必要时按位置兜底归类；正式生成时请显式命名，避免误判。

示例（`python-pptx`）：

```python
pic = slide.shapes.add_picture("bg.png", 0, 0, width=SW, height=SH)
pic.name = "BG_COVER_BASE"

tb = slide.shapes.add_textbox(...)
tb.name = "ANIM_TITLE_MAIN"

card = slide.shapes.add_shape(...)
card.name = "ANIM_CARD_1_TOP_BLOCK"

seal = slide.shapes.add_shape(...)
seal.name = "ANIM_SEAL_MAIN"
```

---

## 3. 动画效果选择

只允许：

- **Fade**（淡入）：默认选择，适合文字、卡片、印章、底栏。
- **Wipe**（擦除）：仅用于细线、色带、分隔条、需要方向感的元素。

禁止：

- 弹跳、旋转、飞入、缩放脉冲、百叶窗、棋盘、随机效果。
- 逐字打字机效果（信息密度高时拖沓，且容易与中文断行冲突）。
- 同一元素叠加多个动画。
- 背景元素动画（包括水印），静态背景才能稳住画面。

触发方式统一为 `WithPrevious`，由时间延迟控制阶梯，避免必须点击的空洞感。

COM 常量：

```powershell
$FADE = 10            # msoAnimEffectFade
$WIPE = 22            # msoAnimEffectWipe
$WITH_PREV = 2        # msoAnimTriggerWithPrevious
$AFTER_PREV = 3       # msoAnimTriggerAfterPrevious
$PP_SAVE_PPTX = 24    # ppSaveAsOpenXMLPresentation
```

---

## 4. 三梯队 1.1s 阶梯时间表

每页入场总完成时间 ≤ **1.1s**。所有时长以秒计。

| 梯队 | 元素 | 效果 | 时长 | 起始延迟 | 说明 |
| :--- | :--- | :--- | :--- | :--- | :--- |
| 1 | `ANIM_TITLE_*` | Fade | 0.45s | 0.05s 起，每个 +0.04s，上限 0.55s | 标题先定调 |
| 2 | `ANIM_CARD_*` / `ANIM_WIPE_*` | Fade / Wipe | 0.45s | 按组号：`min(0.55, (组号-1) × 0.10s)` | 组内同步，组间 0.10s 波浪 |
| 3 | `ANIM_FOOTER_BAR_*` / `ANIM_SEAL_*` | Fade | 0.45s | `min(0.62, 最大卡片延迟 + 0.10s)` | 压轴浮现 |

时间校验：

- 最晚开始 ≤ 0.62s，加 0.45s 时长 = **1.07s ≤ 1.1s**。
- 卡片组号不要超过 6；组号 1~6 对应延迟 0 / 0.10 / 0.20 / 0.30 / 0.40 / 0.50s。
- 每页前景动画总数上限默认 **18**；超过时按 标题 → 卡片 → 底栏/印章 顺序截断。
- 画面复杂页可减少卡片数量或合并卡片组，不要突破时间上限。

**排序规则**：卡片按 `组号 → Top → Left` 排序；同组卡片同时开始，保证视觉整齐。标题按遍历顺序递增 0.04s。

---

## 5. 页面切换规范

- 默认所有页面：平滑淡入切换，时长 **0.45s**。
- 重点页（封面、篇章页、高潮页、结尾页，由 `-HeroSlides` 指定）：时长 **0.75s**。
- 主效果：`ppEffectFadeSmoothly`（3849）；失败时回退 `ppEffectFade`（1793）。
- 不使用推拉、百叶窗、立方体等花哨切换。
- 切换时长与入场动画叠加感要轻，重点页 0.75s 足够。

---

## 6. 注入脚本参数

```powershell
powershell -ExecutionPolicy Bypass -File scripts/inject_ppt_animations.ps1 `
  -InputPptx "work/deck-static.pptx" `
  -OutputPptx "work/deck-animated.pptx" `
  -HeroSlides @(1, 20) `
  -MaxEffectsPerSlide 18 `
  -PreviewDir "work/preview" `
  -PreviewSlides @(1, 2, 5)
```

| 参数 | 默认 | 说明 |
| :--- | :--- | :--- |
| `-InputPptx` | 必填 | 输入 PPTX 路径 |
| `-OutputPptx` | 与输入同目录 `*_animated.pptx` | 输出 PPTX 路径 |
| `-HeroSlides` | `@(1, 30)` | 重点页页码（1 开始） |
| `-MaxEffectsPerSlide` | `18` | 每页前景动画上限 |
| `-PreviewDir` | 空 | 指定后导出预览 PNG |
| `-PreviewSlides` | 空 | 要导出的页码；为空时导出全部（若指定 PreviewDir） |

行为：

1. 校验输入文件存在；创建输出目录与预览目录。
2. 打开 PowerPoint，遍历全部页面设置切换。
3. 每页清空旧动画（幂等），按名称分类形状。
4. 注入三梯队动画并限制数量。
5. 另存输出文件；按需导出预览。
6. `finally` 中关闭演示文稿、退出 PowerPoint、释放 COM 对象。
7. 任何单页/单形状失败只记录警告，不中断整体；最终打印 `ANIMATION_DONE` 统计。

---

## 7. 验收要点

- 用 PowerPoint 打开输出文件无修复提示。
- 抽查 5~8 页：标题先现、卡片阶梯、底栏/印章收尾，整体 ≤1.1s。
- 背景、圆盘、水印全程静止，不闪烁。
- 重复运行脚本结果稳定（不会叠加旧动画）。
- 检查动画窗格中无多余/重复效果。
- 若要交付无动画版，保留静态 PPTX；交付版使用动画版。
