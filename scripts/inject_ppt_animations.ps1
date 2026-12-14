<#
.SYNOPSIS
    为 PowerPoint 演示文稿注入克制、高级的原生入场动画与页面切换。

.DESCRIPTION
    通过 Windows PowerPoint COM 自动化实现，避免手写易损坏的 PPTX 动画 XML。
    - 自动跳过 BG_* / BG_WATERMARK_* / 页码 / 全屏背景 / 极细线。
    - 按 ANIM_TITLE_* → ANIM_CARD_<n>_* / ANIM_WIPE_* → ANIM_FOOTER_BAR_* / ANIM_SEAL_*
      三梯队注入 Fade / Wipe 动画。
    - 组内同步、组间 0.10s 阶梯，每页入场总时长不超过 1.1s。
    - 每页前景动画数量受 MaxEffectsPerSlide 限制。
    - 幂等：每次运行先清空该页既有自定义动画。
    - 全程 try/catch，单页/单形状失败只告警不中断。

.PARAMETER InputPptx
    输入 PPTX 路径（必填）。

.PARAMETER OutputPptx
    输出 PPTX 路径。留空时默认在输入文件同目录生成 "<原名>_animated.pptx"。

.PARAMETER HeroSlides
    重点页页码数组（1 开始）。这些页面的切换时长使用 0.75s，其余为 0.45s。
    默认 @(1, 30)。

.PARAMETER MaxEffectsPerSlide
    每页最多添加的前景动画数量，默认 18。

.PARAMETER PreviewDir
    可选：导出预览 PNG 的目录。留空则不导出。

.PARAMETER PreviewSlides
    可选：要导出的页码数组。指定 PreviewDir 且此参数为空时导出全部页面。

.PARAMETER Help
    显示帮助并退出。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File scripts/inject_ppt_animations.ps1 `
        -InputPptx "work/deck-static.pptx" `
        -OutputPptx "work/deck-animated.pptx" `
        -HeroSlides @(1, 20) `
        -MaxEffectsPerSlide 18 `
        -PreviewDir "work/preview" `
        -PreviewSlides @(1, 2, 5)
#>
[CmdletBinding()]
param(
    [string]$InputPptx = "",
    [string]$OutputPptx = "",
    [int[]]$HeroSlides = @(1, 30),
    [int]$MaxEffectsPerSlide = 18,
    [string]$PreviewDir = "",
    [int[]]$PreviewSlides = @(),
    [switch]$Help
)

$ErrorActionPreference = "Stop"

# PowerPoint COM 常量
$FADE = 10            # msoAnimEffectFade
$WIPE = 22            # msoAnimEffectWipe
$WITH_PREV = 2        # msoAnimTriggerWithPrevious
$AFTER_PREV = 3       # msoAnimTriggerAfterPrevious
$PP_SAVE_PPTX = 24    # ppSaveAsOpenXMLPresentation
$EFFECT_FADE_SMOOTH = 3849
$EFFECT_FADE = 1793

function Write-Log {
    param([string]$Message)
    Write-Host ("[ANIM] " + $Message)
}

function Show-Usage {
    @"
inject_ppt_animations.ps1 — PowerPoint 原生克制动画注入

用法:
  powershell -ExecutionPolicy Bypass -File scripts/inject_ppt_animations.ps1 `
      -InputPptx <输入.pptx> [-OutputPptx <输出.pptx>] [-HeroSlides @(1,30)] `
      [-MaxEffectsPerSlide 18] [-PreviewDir <目录>] [-PreviewSlides @(1,2,3)]

参数:
  -InputPptx            必填，输入 PPTX 路径
  -OutputPptx           输出 PPTX；默认 "<输入名>_animated.pptx"
  -HeroSlides           重点页页码（切换 0.75s），默认 @(1, 30)
  -MaxEffectsPerSlide   每页动画上限，默认 18
  -PreviewDir           预览 PNG 输出目录；留空不导出
  -PreviewSlides        预览页码；留空导出全部（配合 PreviewDir）
  -Help                 显示本帮助

命名协议:
  BG_* / BG_WATERMARK_*      背景与水印，跳过不动画
  ANIM_TITLE_*               第 1 梯队，Fade
  ANIM_CARD_<n>_*            第 2 梯队，Fade，组间 0.10s 阶梯
  ANIM_WIPE_*                第 2 梯队，Wipe
  ANIM_FOOTER_BAR_*          第 3 梯队，Fade
  ANIM_SEAL_*                第 3 梯队，Fade
  含 PAGE 的形状              页码，跳过

要求: Windows + 桌面版 Microsoft PowerPoint。
"@ | Write-Host
}

if ($Help -or [string]::IsNullOrWhiteSpace($InputPptx)) {
    Show-Usage
    if ($Help) { exit 0 } else { exit 1 }
}

$totalEffects = 0
$slideCount = 0
$ok = $false
$ppt = $null
$pres = $null

try {
    # ---------------- 0. 参数校验与路径准备 ----------------
    if (-not (Test-Path -LiteralPath $InputPptx)) {
        throw "找不到输入文件: $InputPptx"
    }
    $inPath = (Resolve-Path -LiteralPath $InputPptx).Path
    if (-not (Test-Path -LiteralPath $inPath -PathType Leaf)) {
        throw "InputPptx 不是文件: $inPath"
    }

    if ([string]::IsNullOrWhiteSpace($OutputPptx)) {
        $inDir = Split-Path -Parent $inPath
        $inBase = [System.IO.Path]::GetFileNameWithoutExtension($inPath)
        $OutputPptx = Join-Path $inDir ($inBase + "_animated.pptx")
    }
    $outPath = [System.IO.Path]::GetFullPath($OutputPptx)
    $outDir = Split-Path -Parent $outPath
    if (-not (Test-Path -LiteralPath $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }

    if ($outPath -ieq $inPath) {
        throw "OutputPptx 不能与 InputPptx 相同，请指定不同输出路径"
    }

    $maxFx = 18
    if ($MaxEffectsPerSlide -gt 0) {
        $maxFx = [Math]::Min(60, $MaxEffectsPerSlide)
    }
    if ($HeroSlides -eq $null) { $HeroSlides = @() }
    if ($PreviewSlides -eq $null) { $PreviewSlides = @() }

    # 覆盖旧输出前确认路径已解析
    if (Test-Path -LiteralPath $outPath) {
        Remove-Item -LiteralPath $outPath -Force
    }

    Write-Log ("input : " + $inPath)
    Write-Log ("output: " + $outPath)
    Write-Log ("maxFx : " + $maxFx)

    # ---------------- 1. 启动 PowerPoint 并打开 ----------------
    try {
        $ppt = New-Object -ComObject PowerPoint.Application
    } catch {
        throw ("无法启动 Microsoft PowerPoint COM，请确认已安装桌面版 PowerPoint: " + $_.Exception.Message)
    }
    try { $ppt.Visible = -1 } catch { }

    # ReadOnly=0, Untitled=0, WithWindow=-1
    $pres = $ppt.Presentations.Open($inPath, 0, 0, -1)
    if ($null -eq $pres) {
        throw "PowerPoint 未能打开演示文稿: $inPath"
    }

    $slideCount = [int]$pres.Slides.Count
    if ($slideCount -le 0) {
        throw "演示文稿中没有幻灯片: $inPath"
    }
    Write-Log ("slides: " + $slideCount)

    # ---------------- 2. 页面切换 ----------------
    for ($i = 1; $i -le $slideCount; $i++) {
        try {
            $sld = $pres.Slides.Item($i)
            $dur = 0.45
            if ($HeroSlides -contains $i) { $dur = 0.75 }

            $applied = $false
            try {
                $sld.SlideShowTransition.EntryEffect = $EFFECT_FADE_SMOOTH
                $applied = $true
            } catch {
                try {
                    $sld.SlideShowTransition.EntryEffect = $EFFECT_FADE
                    $applied = $true
                } catch {
                    Write-Log ("warn transition slide " + $i + " : " + $_.Exception.Message)
                }
            }
            if ($applied) {
                try { $sld.SlideShowTransition.Duration = [single]$dur } catch { }
                try { $sld.SlideShowTransition.AdvanceOnClick = -1 } catch { }
            }
        } catch {
            Write-Log ("warn transition outer slide " + $i + " : " + $_.Exception.Message)
        }
    }
    Write-Log "transitions applied"

    # ---------------- 3. 分层入场动画 ----------------
    for ($i = 1; $i -le $slideCount; $i++) {
        $added = 0
        try {
            $sld = $pres.Slides.Item($i)
            $seq = $sld.TimeLine.MainSequence

            # 幂等：清空该页既有自定义动画
            try {
                $guard = 0
                while ([int]$seq.Count -gt 0 -and $guard -lt 500) {
                    $seq.Item(1).Delete()
                    $guard++
                }
            } catch {
                Write-Log ("warn clear old fx slide " + $i + " : " + $_.Exception.Message)
            }

            $titles = @()
            $cards = @()
            $tails = @()

            foreach ($sh in $sld.Shapes) {
                try {
                    $nm = [string]$sh.Name
                    $w = [double]$sh.Width
                    $h = [double]$sh.Height
                    $top = [double]$sh.Top

                    # 跳过背景、水印、页码、全屏图、极细线
                    if ($nm -like "BG_WATERMARK_*") { continue }
                    if ($nm -like "BG_*") { continue }
                    if ($nm -eq "BG") { continue }
                    if ($nm -like "*PAGE*") { continue }
                    if ($w -ge 900) { continue }
                    if ($h -lt 5) { continue }

                    if ($nm -like "ANIM_TITLE_*") {
                        $titles += $sh
                    } elseif ($nm -like "ANIM_FOOTER_BAR_*") {
                        $tails += $sh
                    } elseif ($nm -like "ANIM_SEAL_*") {
                        $tails += $sh
                    } elseif ($nm -like "ANIM_CARD_*") {
                        $cards += $sh
                    } elseif ($nm -like "ANIM_WIPE_*") {
                        $cards += $sh
                    } elseif ($top -lt 118 -and $h -ge 14) {
                        # 兜底：未命名但位于顶部的标题类形状
                        $titles += $sh
                    } elseif ($top -lt 505) {
                        # 兜底：未命名但位于内容区的卡片类形状
                        $cards += $sh
                    }
                } catch {
                    # 单个形状读取失败不影响整页
                }
            }

            # 卡片按 组号 → 上 → 左 排序
            $entries = @()
            foreach ($sh in $cards) {
                $g = 90
                $shName = [string]$sh.Name
                if ($shName -match "ANIM_(?:CARD|WIPE)_(\d+)") {
                    $g = [int]$Matches[1]
                }
                $entries += [pscustomobject]@{
                    Shape = $sh
                    Group = $g
                    Left  = [double]$sh.Left
                    Top   = [double]$sh.Top
                }
            }
            $entries = @($entries | Sort-Object Group, Top, Left)

            # 第 1 梯队：标题
            $titleIdx = 0
            $titleMaxDelay = 0.0
            foreach ($sh in $titles) {
                if ($added -ge $maxFx) { break }
                try {
                    $d = [Math]::Min(0.55, 0.05 + 0.04 * $titleIdx)
                    $eff = $seq.AddEffect($sh, $FADE, 0, $WITH_PREV)
                    $eff.Timing.Duration = [single]0.45
                    $eff.Timing.TriggerDelayTime = [single]$d
                    if ($d -gt $titleMaxDelay) { $titleMaxDelay = $d }
                    $added++
                    $titleIdx++
                } catch {
                    Write-Log ("warn title fx slide " + $i + " : " + $_.Exception.Message)
                }
            }

            # 第 2 梯队：卡片（组内同步，组间 0.10s 波浪）
            $grpDelay = @{}
            $maxCardDelay = 0.0
            foreach ($e in $entries) {
                if ($added -ge $maxFx) { break }
                try {
                    $g = [int]$e.Group
                    if (-not $grpDelay.ContainsKey($g)) {
                        $d = [Math]::Min(0.55, [Math]::Max(0.0, ($g - 1) * 0.10))
                        $grpDelay[$g] = $d
                    }
                    $d = [double]$grpDelay[$g]
                    if ($d -gt $maxCardDelay) { $maxCardDelay = $d }

                    $fx = $FADE
                    if ([string]$e.Shape.Name -like "ANIM_WIPE_*") { $fx = $WIPE }
                    $eff = $seq.AddEffect($e.Shape, $fx, 0, $WITH_PREV)
                    $eff.Timing.Duration = [single]0.45
                    $eff.Timing.TriggerDelayTime = [single]$d
                    $added++
                } catch {
                    Write-Log ("warn card fx slide " + $i + " : " + $_.Exception.Message)
                }
            }

            # 第 3 梯队：底栏 + 印章 压轴（最迟 0.62s 开始，1.07s 内收束）
            $baseDelay = [Math]::Max($titleMaxDelay, $maxCardDelay)
            $tailDelay = [Math]::Min(0.62, $baseDelay + 0.10)
            foreach ($sh in $tails) {
                if ($added -ge $maxFx) { break }
                try {
                    $eff = $seq.AddEffect($sh, $FADE, 0, $WITH_PREV)
                    $eff.Timing.Duration = [single]0.45
                    $eff.Timing.TriggerDelayTime = [single]$tailDelay
                    $added++
                } catch {
                    Write-Log ("warn tail fx slide " + $i + " : " + $_.Exception.Message)
                }
            }
        } catch {
            Write-Log ("warn slide " + $i + " : " + $_.Exception.Message)
        }

        $totalEffects += $added
        Write-Log ("slide {0:D2}  effects: {1}" -f $i, $added)
    }

    # ---------------- 4. 另存为动画版 ----------------
    try {
        $pres.SaveAs($outPath, $PP_SAVE_PPTX)
    } catch {
        $pres.SaveAs($outPath)
    }
    Write-Log ("saved : " + $outPath)

    # ---------------- 5. 可选：导出预览 PNG ----------------
    if (-not [string]::IsNullOrWhiteSpace($PreviewDir)) {
        try {
            if (-not (Test-Path -LiteralPath $PreviewDir)) {
                New-Item -ItemType Directory -Path $PreviewDir -Force | Out-Null
            }
            $exportList = @()
            if ($PreviewSlides -ne $null -and $PreviewSlides.Count -gt 0) {
                $exportList = $PreviewSlides
            } else {
                $exportList = 1..$slideCount
            }
            foreach ($n in $exportList) {
                if ($n -ge 1 -and $n -le $slideCount) {
                    $png = Join-Path $PreviewDir ("P{0:D2}.png" -f [int]$n)
                    try {
                        $pres.Slides.Item([int]$n).Export($png, "PNG", 1920, 1080)
                        Write-Log ("png   : " + $png)
                    } catch {
                        Write-Log ("warn png " + $n + " : " + $_.Exception.Message)
                    }
                } else {
                    Write-Log ("warn preview slide out of range: " + $n)
                }
            }
        } catch {
            Write-Log ("warn preview export: " + $_.Exception.Message)
        }
    }

    $ok = $true
} catch {
    Write-Host ("[ANIM] ERROR: " + $_.Exception.Message)
} finally {
    if ($null -ne $pres) {
        try { $pres.Saved = -1 } catch { }
        try { $pres.Close() } catch { }
    }
    if ($null -ne $ppt) {
        try { $ppt.Quit() } catch { }
    }
    if ($null -ne $pres) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch { }
    }
    if ($null -ne $ppt) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) } catch { }
    }
    $pres = $null
    $ppt = $null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

if ($ok) {
    Write-Host ("[ANIM] total effects: " + $totalEffects)
    Write-Host ("ANIMATION_DONE: {0} | Slides: {1}" -f $outPath, $slideCount)
    exit 0
} else {
    exit 1
}
