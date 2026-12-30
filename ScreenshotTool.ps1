<#
.SYNOPSIS
    PowerShell 托盘截图与按键序列工具（无管理员权限环境可用）
.DESCRIPTION
    - 全局热键：全屏 / 当前窗口 / 多个自定义固定区域（支持单键、组合键及鼠标侧键）
    - 多图批量记录：开始记录 → 连续截图 → 结束记录，自动按 Excel 行高构造 CF_HTML 复合表格写入剪贴板
    - TSV 按键序列：按组管理操作步骤（粘贴文本、按键、截图、记录），支持手动步进与固定间隔自动执行
    - 角落状态悬浮条（HUD）：置顶、不抢焦点、鼠标穿透，实时显示录制张数与序列进度
    - 配置持久化到脚本同目录 config.json
.PARAMETER Test
    运行内置自检（不启动托盘/热键），输出 PASS/FAIL 后退出。
.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File ScreenshotTool.ps1
.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File ScreenshotTool.ps1 -Test
#>
[CmdletBinding()]
param([switch]$Test)

# ============================================================
# 日志
# ============================================================
function Write-Log {
    param([string]$Message)
    $line = "[{0}] {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    try {
        Add-Content -LiteralPath (Join-Path $PSScriptRoot 'log.txt') -Value $line -Encoding UTF8 -ErrorAction Stop
    } catch {
        try { Add-Content -LiteralPath (Join-Path $env:TEMP 'ScreenshotTool.log.txt') -Value $line -Encoding UTF8 -ErrorAction Stop } catch {}
    }
}

# ============================================================
# 配置读写
# ============================================================
$script:ConfigPath = Join-Path $PSScriptRoot 'config.json'

function Copy-Region {
    param($Region)
    return [pscustomobject]@{
        name   = [string]$Region.name
        x1     = [int]$Region.x1
        y1     = [int]$Region.y1
        x2     = [int]$Region.x2
        y2     = [int]$Region.y2
        hotkey = [string]$Region.hotkey
    }
}

function Get-DefaultConfig {
    $pictures = [Environment]::GetFolderPath('MyPictures')
    $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen
    return [pscustomobject]@{
        saveDir     = Join-Path $pictures 'Screenshots'
        prefix      = 'shot'
        saveToFile  = $false
        showBalloon = $true
        format      = 'png'
        jpgQuality  = 90
        padWidth    = 4
        hotkeys     = [pscustomobject]@{
            fullScreen = 'Ctrl+Shift+F1'
            window     = 'Ctrl+Shift+F2'
        }
        regions     = @(
            [pscustomobject]@{
                name   = '区域1'
                x1     = [int]$vs.X
                y1     = [int]$vs.Y
                x2     = [int]($vs.X + $vs.Width)
                y2     = [int]($vs.Y + $vs.Height)
                hotkey = 'Ctrl+Shift+F3'
            }
        )
        batch       = [pscustomobject]@{
            excelRowHeightPt = 18.75
            gapRows          = 1
            maxHistory       = 20
            fontFamily       = '游ゴシック'
            fontSizePt       = 11.0
            startHotkey      = ''
            endHotkey        = ''
        }
        sequence    = [pscustomobject]@{
            tsvPath        = ''
            autoIntervalMs = 500
            showHud        = $true
            hudPosition    = 'BottomRight'
            hotkeys        = [pscustomobject]@{
                prevGroup  = ''
                nextGroup  = ''
                prevStep   = ''
                nextStep   = ''
                autoToggle = ''
            }
        }
    }
}

function Read-BoolProp {
    param($Obj, [string]$PropName, [bool]$DefaultVal)
    if ($null -eq $Obj -or $null -eq $Obj.PSObject.Properties[$PropName]) { return $DefaultVal }
    $v = $Obj.($PropName)
    if ($null -eq $v) { return $DefaultVal }
    if ($v -is [bool]) { return [bool]$v }
    return (("$v" -ieq 'true') -or ("$v" -eq '1'))
}

function Read-StringProp {
    param($Obj, [string]$PropName, [string]$DefaultVal)
    if ($null -eq $Obj -or $null -eq $Obj.PSObject.Properties[$PropName]) { return $DefaultVal }
    $v = $Obj.($PropName)
    if ($null -eq $v) { return '' }
    return [string]$v
}

function Merge-Config($def, $c) {
    $format = if ($c.format -and ($c.format -ieq 'png' -or $c.format -ieq 'jpg')) { $c.format.ToLower() } else { $def.format }
    $pad = if ($null -ne $c.padWidth) { [int]$c.padWidth } else { $def.padWidth }
    if ($pad -lt 1) { $pad = 1 }
    if ($pad -gt 6) { $pad = 6 }
    $jpgQuality = if ($null -ne $c.jpgQuality) { [int]$c.jpgQuality } else { $def.jpgQuality }
    if ($jpgQuality -lt 10) { $jpgQuality = 10 }
    if ($jpgQuality -gt 100) { $jpgQuality = 100 }
    $saveToFile = Read-BoolProp $c 'saveToFile' $def.saveToFile
    $showBalloon = Read-BoolProp $c 'showBalloon' $def.showBalloon

    # 区域列表：新格式 regions 数组；旧格式单 region 自动迁移
    $regions = @()
    if ($c.regions) {
        $regions = @($c.regions) | ForEach-Object {
            [pscustomobject]@{
                name   = if ($_.name) { [string]$_.name } else { '区域' }
                x1     = if ($null -ne $_.x1) { [int]$_.x1 } else { 0 }
                y1     = if ($null -ne $_.y1) { [int]$_.y1 } else { 0 }
                x2     = if ($null -ne $_.x2) { [int]$_.x2 } else { 0 }
                y2     = if ($null -ne $_.y2) { [int]$_.y2 } else { 0 }
                hotkey = if ($null -ne $_.hotkey) { [string]$_.hotkey } else { '' }
            }
        }
    } elseif ($c.region) {
        $oldHk = Read-StringProp $c.hotkeys 'region' $def.regions[0].hotkey
        $regions = @([pscustomobject]@{
            name   = '区域1'
            x1     = if ($null -ne $c.region.x) { [int]$c.region.x } else { $def.regions[0].x1 }
            y1     = if ($null -ne $c.region.y) { [int]$c.region.y } else { $def.regions[0].y1 }
            x2     = if ($null -ne $c.region.x -and $null -ne $c.region.w) { ([int]$c.region.x + [int]$c.region.w) } else { $def.regions[0].x2 }
            y2     = if ($null -ne $c.region.y -and $null -ne $c.region.h) { ([int]$c.region.y + [int]$c.region.h) } else { $def.regions[0].y2 }
            hotkey = $oldHk
        })
    } else {
        $regions = @($def.regions)
    }
    if ($regions.Count -eq 0) { $regions = @($def.regions) }

    $fullHk = Read-StringProp $c.hotkeys 'fullScreen' $def.hotkeys.fullScreen
    $winHk  = Read-StringProp $c.hotkeys 'window'     $def.hotkeys.window

    # 多图贴 Excel 配置
    $bSrc = $c.batch
    $rowHt = if ($bSrc -and $null -ne $bSrc.excelRowHeightPt) { [double]$bSrc.excelRowHeightPt } else { [double]$def.batch.excelRowHeightPt }
    if ($rowHt -lt 5.0) { $rowHt = 5.0 }
    if ($rowHt -gt 200.0) { $rowHt = 200.0 }
    $gapRows = if ($bSrc -and $null -ne $bSrc.gapRows) { [int]$bSrc.gapRows } else { [int]$def.batch.gapRows }
    if ($gapRows -lt 0) { $gapRows = 0 }
    if ($gapRows -gt 20) { $gapRows = 20 }
    $maxHistory = if ($bSrc -and $null -ne $bSrc.maxHistory) { [int]$bSrc.maxHistory } else { [int]$def.batch.maxHistory }
    if ($maxHistory -lt 0) { $maxHistory = 0 }
    if ($maxHistory -gt 9999) { $maxHistory = 9999 }
    $fontFamily = Read-StringProp $bSrc 'fontFamily' $def.batch.fontFamily
    $fontSizePt = if ($bSrc -and $null -ne $bSrc.fontSizePt) { [double]$bSrc.fontSizePt } else { [double]$def.batch.fontSizePt }
    if ($fontSizePt -lt 6.0) { $fontSizePt = 6.0 }
    if ($fontSizePt -gt 72.0) { $fontSizePt = 72.0 }

    # 按键序列配置
    $sSrc = $c.sequence
    $autoMs = if ($sSrc -and $null -ne $sSrc.autoIntervalMs) { [int]$sSrc.autoIntervalMs } else { [int]$def.sequence.autoIntervalMs }
    if ($autoMs -lt 50) { $autoMs = 50 }
    if ($autoMs -gt 60000) { $autoMs = 60000 }
    $hudPos = Read-StringProp $sSrc 'hudPosition' $def.sequence.hudPosition
    if ($hudPos -notin @('BottomRight', 'TopRight', 'TopLeft', 'BottomLeft')) { $hudPos = 'BottomRight' }
    $sHk = if ($sSrc) { $sSrc.hotkeys } else { $null }

    return [pscustomobject]@{
        saveDir     = if ($c.saveDir) { [string]$c.saveDir } else { $def.saveDir }
        prefix      = if ($c.prefix)  { [string]$c.prefix }  else { $def.prefix }
        saveToFile  = $saveToFile
        format      = $format
        jpgQuality  = $jpgQuality
        padWidth    = $pad
        showBalloon = $showBalloon
        hotkeys     = [pscustomobject]@{
            fullScreen = $fullHk
            window     = $winHk
        }
        regions     = $regions
        batch       = [pscustomobject]@{
            excelRowHeightPt = $rowHt
            gapRows          = $gapRows
            maxHistory       = $maxHistory
            fontFamily       = $fontFamily
            fontSizePt       = $fontSizePt
            startHotkey      = Read-StringProp $bSrc 'startHotkey' $def.batch.startHotkey
            endHotkey        = Read-StringProp $bSrc 'endHotkey'   $def.batch.endHotkey
        }
        sequence    = [pscustomobject]@{
            tsvPath        = Read-StringProp $sSrc 'tsvPath' $def.sequence.tsvPath
            autoIntervalMs = $autoMs
            showHud        = Read-BoolProp $sSrc 'showHud' $def.sequence.showHud
            hudPosition    = $hudPos
            hotkeys        = [pscustomobject]@{
                prevGroup  = Read-StringProp $sHk 'prevGroup'  $def.sequence.hotkeys.prevGroup
                nextGroup  = Read-StringProp $sHk 'nextGroup'  $def.sequence.hotkeys.nextGroup
                prevStep   = Read-StringProp $sHk 'prevStep'   $def.sequence.hotkeys.prevStep
                nextStep   = Read-StringProp $sHk 'nextStep'   $def.sequence.hotkeys.nextStep
                autoToggle = Read-StringProp $sHk 'autoToggle' $def.sequence.hotkeys.autoToggle
            }
        }
    }
}

function Read-Config {
    if (-not (Test-Path -LiteralPath $script:ConfigPath)) {
        return Get-DefaultConfig
    }
    try {
        $parsed = Get-Content -LiteralPath $script:ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($parsed) { return Merge-Config (Get-DefaultConfig) $parsed }
    } catch {
        Write-Log "config.json 解析失败: $($_.Exception.Message)，使用默认配置"
    }
    return Get-DefaultConfig
}

function Save-Config {
    $json = $script:Config | ConvertTo-Json -Depth 8
    [System.IO.File]::WriteAllText($script:ConfigPath, $json, (New-Object System.Text.UTF8Encoding($false)))
}

# ============================================================
# 热键字符串转换（支持单键、组合键、鼠标侧键 XButton1/XButton2）
# ============================================================
function ConvertFrom-HotkeyString {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $mods = [uint32]0
    $vk = $null
    foreach ($tok in ($Text -split '\+')) {
        $t = $tok.Trim()
        if (-not $t) { return $null }
        switch -Regex ($t) {
            '^(Ctrl|Control)$'        { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_CONTROL }
            '^Alt$'                   { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_ALT }
            '^Shift$'                 { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_SHIFT }
            '^Win$'                   { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_WIN }
            '^(XButton1|Mouse4)$'     {
                if ($null -ne $vk) { return $null }
                $vk = [int][ScreenshotTool.NativeMethods]::VK_XBUTTON1
            }
            '^(XButton2|Mouse5)$'     {
                if ($null -ne $vk) { return $null }
                $vk = [int][ScreenshotTool.NativeMethods]::VK_XBUTTON2
            }
            default {
                if ($null -ne $vk) { return $null }   # 两个主键 → 非法
                if ($t -match '^[0-9]$') { $vk = 0x30 + [int]$t }
                else {
                    try { $vk = ([int][Enum]::Parse([System.Windows.Forms.Keys], $t, $true)) -band 0xFFFF }
                    catch { return $null }
                }
            }
        }
    }
    if ($null -eq $vk) { return $null }
    return [pscustomobject]@{ Mods = $mods; Vk = [uint32]$vk }
}

function ConvertTo-HotkeyString {
    param([uint32]$Mods, [uint32]$Vk)
    $parts = New-Object System.Collections.Generic.List[string]
    if ($Mods -band [ScreenshotTool.NativeMethods]::MOD_CONTROL) { $parts.Add('Ctrl') }
    if ($Mods -band [ScreenshotTool.NativeMethods]::MOD_SHIFT)   { $parts.Add('Shift') }
    if ($Mods -band [ScreenshotTool.NativeMethods]::MOD_ALT)     { $parts.Add('Alt') }
    if ($Mods -band [ScreenshotTool.NativeMethods]::MOD_WIN)     { $parts.Add('Win') }
    if ($Vk -eq [ScreenshotTool.NativeMethods]::VK_XBUTTON1)     { $parts.Add('XButton1') }
    elseif ($Vk -eq [ScreenshotTool.NativeMethods]::VK_XBUTTON2) { $parts.Add('XButton2') }
    elseif ($Vk -ge 0x30 -and $Vk -le 0x39)                      { $parts.Add([string]($Vk - 0x30)) }
    else                                                         { $parts.Add(([System.Windows.Forms.Keys]$Vk).ToString()) }
    return ($parts -join '+')
}

# ============================================================
# 通知与状态悬浮条（HUD）
# ============================================================
function Show-Balloon {
    param([string]$Text, [string]$Type = 'info')
    if ($Type -eq 'info' -and $script:Config -and -not $script:Config.showBalloon) { return }
    if (-not $script:notifyIcon) { return }
    try {
        $tip = [System.Windows.Forms.ToolTipIcon]::Info
        if ($Type -eq 'error') { $tip = [System.Windows.Forms.ToolTipIcon]::Error }
        if ($Type -eq 'warn')  { $tip = [System.Windows.Forms.ToolTipIcon]::Warning }
        $script:notifyIcon.BalloonTipTitle = '截图工具'
        $script:notifyIcon.BalloonTipText = $Text
        $script:notifyIcon.BalloonTipIcon = $tip
        $script:notifyIcon.ShowBalloonTip(2500)
    } catch {
        Write-Log "气球提示失败: $($_.Exception.Message)"
    }
}

function Format-StepPreview {
    param([string]$Step)
    if (-not $Step) { return '' }
    if ($Step.Length -gt 28) { return $Step.Substring(0, 28) + '…' }
    return $Step
}

function Update-Hud {
    if (-not $script:Config) { return }
    $wantHud = [bool]$script:Config.sequence.showHud
    if (-not $wantHud) {
        if ($script:HudForm -and -not $script:HudForm.IsDisposed -and $script:HudForm.Visible) {
            $script:HudForm.Hide()
        }
        return
    }
    if (-not $script:HudForm -or $script:HudForm.IsDisposed) {
        $script:HudForm = New-Object ScreenshotTool.HudForm
    }
    $script:HudForm.SetCornerPosition($script:Config.sequence.hudPosition)

    $groups = @($script:seqGroups)
    $recPrefix = if ($script:isRecording) { "● 记录中($($script:batchItems.Count)张)  " } else { '' }
    $autoTag = if ($script:autoRunning) { ' [自动执行中 · Esc急停]' } else { '' }

    if ($groups.Count -gt 0) {
        if ($script:seqGroupIndex -lt 0 -or $script:seqGroupIndex -ge $groups.Count) { $script:seqGroupIndex = 0 }
        $g = $groups[$script:seqGroupIndex]
        $total = @($g.steps).Count
        $cur = $script:seqStepIndex
        $mainLine = "${recPrefix}[$($script:seqGroupIndex + 1)/$($groups.Count) $($g.name)] 进度 $cur/$total$autoTag"
        if ($total -eq 0) {
            $subLine = '本组无操作步骤'
        } elseif ($cur -lt $total) {
            $subLine = "下一步: $(Format-StepPreview $g.steps[$cur])"
        } else {
            $subLine = '本组已执行完毕（按「上一个」可回退）'
        }
    } else {
        if ($script:isRecording) {
            $mainLine = "● 多图记录中：已截 $($script:batchItems.Count) 张"
            $subLine = '截图后按「结束记录」生成 Excel 粘贴板'
        } else {
            $mainLine = '截图工具就绪'
            $subLine = '未加载 TSV 按键序列'
        }
    }

    $script:HudForm.UpdateStatus($mainLine, $subLine, $script:isRecording, $script:autoRunning)
    if (-not $script:HudForm.Visible) {
        $script:HudForm.Show()
    }
}

# ============================================================
# 批量记录 → 历史管理（脚本目录\temp\时间戳）+ CF_HTML 粘贴 Excel
# ============================================================
$script:BatchRoot = Join-Path $PSScriptRoot 'temp'

function Get-BatchHistoryDirs {
    if (-not (Test-Path -LiteralPath $script:BatchRoot -PathType Container)) { return @() }
    return @(Get-ChildItem -LiteralPath $script:BatchRoot -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '^\d{8}_\d{6}(_\d+)?$' } |
        Sort-Object -Property Name)
}

function Prune-BatchHistory {
    param([int]$MaxKeep = -1)
    if ($MaxKeep -lt 0) {
        $MaxKeep = if ($script:Config -and $null -ne $script:Config.batch.maxHistory) { [int]$script:Config.batch.maxHistory } else { 20 }
    }
    if ($MaxKeep -eq 0) { return }  # 0 表示永不自动删除
    $dirs = @(Get-BatchHistoryDirs | Where-Object { $_.FullName -ne $script:batchDir })
    $excess = $dirs.Count - $MaxKeep
    if ($excess -le 0) { return }
    for ($i = 0; $i -lt $excess; $i++) {
        try {
            Remove-Item -LiteralPath $dirs[$i].FullName -Recurse -Force -ErrorAction Stop
        } catch {
            Write-Log "清理历史批次失败 ($($dirs[$i].Name)): $($_.Exception.Message)"
        }
    }
}

function Copy-BatchFolderToClipboard {
    param([string]$FolderPath)
    if (-not (Test-Path -LiteralPath $FolderPath -PathType Container)) {
        Show-Balloon '该历史记录目录已不存在' 'warn'
        return
    }
    $pngs = @(Get-ChildItem -LiteralPath $FolderPath -Filter '*.png' -File -ErrorAction SilentlyContinue | Sort-Object -Property Name)
    if ($pngs.Count -eq 0) {
        Show-Balloon '该历史记录中没有图片' 'warn'
        return
    }
    try {
        $paths = New-Object 'string[]' $pngs.Count
        for ($i = 0; $i -lt $pngs.Count; $i++) { $paths[$i] = $pngs[$i].FullName }
        $rowPt  = [double]$script:Config.batch.excelRowHeightPt
        $gap    = [int]$script:Config.batch.gapRows
        $fontNm = [string]$script:Config.batch.fontFamily
        $fontSz = [double]$script:Config.batch.fontSizePt
        $bytes = [ScreenshotTool.BatchService]::BuildCfHtmlFromFiles($paths, $rowPt, $gap, $fontNm, $fontSz)
        $ok = [ScreenshotTool.BatchService]::TrySetClipboardHtml($bytes)
        $folderName = Split-Path $FolderPath -Leaf
        if ($ok) {
            Show-Balloon "已将历史 [$folderName]（$($pngs.Count) 张）写入 Excel 剪贴板" 'info'
        } else {
            Show-Balloon '写入剪贴板失败，请重试' 'error'
        }
    } catch {
        Write-Log "重复制历史批次失败: $($_.Exception.ToString())"
        Show-Balloon "生成 Excel 剪贴板失败: $($_.Exception.Message)" 'error'
    }
}

function Start-BatchRecord {
    if (-not (Test-Path -LiteralPath $script:BatchRoot -PathType Container)) {
        New-Item -ItemType Directory -Path $script:BatchRoot -Force | Out-Null
    }
    $baseName = Get-Date -Format 'yyyyMMdd_HHmmss'
    $candidate = Join-Path $script:BatchRoot $baseName
    $suffix = 2
    while (Test-Path -LiteralPath $candidate) {
        $candidate = Join-Path $script:BatchRoot ("{0}_{1}" -f $baseName, $suffix)
        $suffix++
    }
    $script:batchDir = $candidate
    New-Item -ItemType Directory -Path $script:batchDir -Force | Out-Null
    $script:batchItems = New-Object System.Collections.ArrayList
    $script:isRecording = $true
    Update-Hud
    Show-Balloon '开始多图记录（截图将暂存，结束时写入 Excel 剪贴板）' 'info'
}

function Stop-BatchRecord {
    if (-not $script:isRecording) {
        Show-Balloon '当前未在记录多图' 'warn'
        return
    }
    $script:isRecording = $false
    $count = if ($script:batchItems) { $script:batchItems.Count } else { 0 }
    if ($count -eq 0) {
        if ($script:batchDir -and (Test-Path -LiteralPath $script:batchDir)) {
            Remove-Item -LiteralPath $script:batchDir -Recurse -Force -ErrorAction SilentlyContinue
        }
        $script:batchDir = $null
        Update-Hud
        Show-Balloon '记录已结束，未截取任何图片' 'warn'
        return
    }
    try {
        $paths   = New-Object 'string[]' $count
        $widths  = New-Object 'int[]' $count
        $heights = New-Object 'int[]' $count
        for ($i = 0; $i -lt $count; $i++) {
            $paths[$i]   = [string]$script:batchItems[$i].path
            $widths[$i]  = [int]$script:batchItems[$i].width
            $heights[$i] = [int]$script:batchItems[$i].height
        }
        $rowPt  = [double]$script:Config.batch.excelRowHeightPt
        $gap    = [int]$script:Config.batch.gapRows
        $fontNm = [string]$script:Config.batch.fontFamily
        $fontSz = [double]$script:Config.batch.fontSizePt
        $bytes = [ScreenshotTool.BatchService]::BuildCfHtmlBytes($paths, $widths, $heights, $rowPt, $gap, $fontNm, $fontSz)
        $ok = [ScreenshotTool.BatchService]::TrySetClipboardHtml($bytes)
        $script:batchDir = $null
        Prune-BatchHistory
        if ($script:notifyIcon) { Build-TrayMenu }
        Update-Hud
        if ($ok) {
            Show-Balloon "记录结束：已将 $count 张图片写入 Excel 剪贴板，可直接 Ctrl+V 粘贴" 'info'
        } else {
            Show-Balloon '记录结束，但写入剪贴板失败，请重试' 'error'
        }
    } catch {
        Write-Log "生成 CF_HTML 失败: $($_.Exception.ToString())"
        Update-Hud
        Show-Balloon "生成 Excel 剪贴板失败: $($_.Exception.Message)" 'error'
    }
}

function Cancel-BatchRecord {
    if (-not $script:isRecording) { return }
    $script:isRecording = $false
    $script:batchItems = New-Object System.Collections.ArrayList
    if ($script:batchDir -and (Test-Path -LiteralPath $script:batchDir)) {
        Remove-Item -LiteralPath $script:batchDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    $script:batchDir = $null
    Update-Hud
    Show-Balloon '已取消多图记录' 'info'
}

# ============================================================
# 截图与保存（核心逻辑在 ScreenshotTool.Core.cs 的 CaptureService）
# ============================================================
function Capture-Save {
    param([int]$X, [int]$Y, [int]$W, [int]$H, [string]$SourceName)
    if ($W -le 0 -or $H -le 0) { return }
    try {
        $filePath = $null; $clipOk = $false; $capW = 0; $capH = 0
        if ($script:isRecording) {
            $idx = $script:batchItems.Count + 1
            $batchPng = Join-Path $script:batchDir ("img_{0:D4}.png" -f $idx)
            # 记录模式：暂存临时 PNG，不覆写剪贴板（避免打断序列中的文本粘贴）
            [ScreenshotTool.CaptureService]::CaptureEx(
                $X, $Y, $W, $H,
                $script:Config.saveDir, $script:Config.prefix, $script:Config.format,
                [int]$script:Config.jpgQuality, [int]$script:Config.padWidth,
                [bool]$script:Config.saveToFile, $false, $batchPng,
                [ref]$filePath, [ref]$clipOk, [ref]$capW, [ref]$capH)
            [void]$script:batchItems.Add([pscustomobject]@{
                path   = $batchPng
                width  = $capW
                height = $capH
            })
            Update-Hud
            $msg = "已记录第 $idx 张 ($SourceName)"
            if ($script:Config.saveToFile -and $filePath) { $msg += "，同时保存: $(Split-Path $filePath -Leaf)" }
            Show-Balloon $msg 'info'
        } else {
            [ScreenshotTool.CaptureService]::CaptureEx(
                $X, $Y, $W, $H,
                $script:Config.saveDir, $script:Config.prefix, $script:Config.format,
                [int]$script:Config.jpgQuality, [int]$script:Config.padWidth,
                [bool]$script:Config.saveToFile, $true, $null,
                [ref]$filePath, [ref]$clipOk, [ref]$capW, [ref]$capH)
            if ($script:Config.saveToFile -and $filePath) {
                $msg = "$SourceName 已保存: $(Split-Path $filePath -Leaf)"
            } else {
                $msg = "$SourceName 已复制到剪切板"
            }
            if (-not $clipOk) { $msg += '（剪切板写入失败）' }
            Show-Balloon $msg 'info'
        }
    } catch {
        Write-Log "截图失败 ($SourceName): $($_.Exception.ToString())"
        Show-Balloon "截图失败: $($_.Exception.Message)" 'error'
    }
}

function Invoke-CaptureFullScreen {
    $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen
    Capture-Save -X $vs.X -Y $vs.Y -W $vs.Width -H $vs.Height -SourceName '全屏'
}

function Invoke-CaptureWindow {
    $hwnd = [ScreenshotTool.CaptureService]::GetFrontWindow()
    if ($hwnd -eq [IntPtr]::Zero) { Show-Balloon '未获取到前台窗口' 'warn'; return }
    if ($hwnd -eq $script:HotkeyForm.Handle) { Show-Balloon '前台为工具自身隐藏窗，未截取' 'warn'; return }
    if ($script:SettingsForm -and -not $script:SettingsForm.IsDisposed -and $hwnd -eq $script:SettingsForm.Handle) {
        Show-Balloon '前台是设置窗口，未截取' 'warn'; return
    }
    if ($script:HudForm -and -not $script:HudForm.IsDisposed -and $hwnd -eq $script:HudForm.Handle) {
        Show-Balloon '前台为状态悬浮条，未截取' 'warn'; return
    }
    if ([ScreenshotTool.CaptureService]::IsMinimized($hwnd)) { Show-Balloon '目标窗口已最小化，未截取' 'warn'; return }
    $wx = 0; $wy = 0; $ww = 0; $wh = 0
    [ScreenshotTool.CaptureService]::GetWindowBounds($hwnd, [ref]$wx, [ref]$wy, [ref]$ww, [ref]$wh)
    if ($ww -le 0 -or $wh -le 0) { Show-Balloon '无法获取窗口区域' 'warn'; return }
    Capture-Save -X $wx -Y $wy -W $ww -H $wh -SourceName '窗口'
}

# 托盘菜单触发「截当前窗口」：菜单关闭后前台才恢复，需延迟再取
function Invoke-CaptureWindowDelayed {
    $t = New-Object System.Windows.Forms.Timer
    $t.Interval = 300
    $t.Add_Tick({
        param($s, $e)
        $s.Stop(); $s.Dispose()
        Invoke-CaptureWindow
    })
    $t.Start()
}

function Invoke-CaptureRegion {
    param([int]$Index)
    $regions = @($script:Config.regions)
    if ($Index -lt 0 -or $Index -ge $regions.Count) { Write-Log "区域索引越界: $Index"; return }
    $reg = $regions[$Index]
    $w = [int]$reg.x2 - [int]$reg.x1
    $h = [int]$reg.y2 - [int]$reg.y1
    if ($w -le 0 -or $h -le 0) { Show-Balloon "区域 '$($reg.name)' 坐标无效（右下角需大于左上角）" 'warn'; return }
    Capture-Save -X $reg.x1 -Y $reg.y1 -W $w -H $h -SourceName "区域 $($reg.name)"
}

function Invoke-CaptureRegionByTarget {
    param([string]$Target)
    $regions = @($script:Config.regions)
    $t = $Target.Trim()
    for ($i = 0; $i -lt $regions.Count; $i++) {
        if ($regions[$i].name -ieq $t) {
            Invoke-CaptureRegion -Index $i
            return
        }
    }
    $num = 0
    if ([int]::TryParse($t, [ref]$num) -and $num -ge 1 -and $num -le $regions.Count) {
        Invoke-CaptureRegion -Index ($num - 1)
        return
    }
    Show-Balloon "未找到指定区域: $t" 'warn'
}

# ============================================================
# TSV 按键序列解析、步进与自动执行
# ============================================================
function Unescape-PasteText {
    param([string]$Raw)
    if ([string]::IsNullOrEmpty($Raw)) { return '' }
    $sb = New-Object System.Text.StringBuilder
    $len = $Raw.Length
    $i = 0
    while ($i -lt $len) {
        $ch = $Raw[$i]
        if ($ch -eq '\' -and ($i + 1) -lt $len) {
            $next = $Raw[$i + 1]
            if ($next -eq 'n') { [void]$sb.Append("`r`n"); $i += 2; continue }
            if ($next -eq 't') { [void]$sb.Append("`t");   $i += 2; continue }
            if ($next -eq '\') { [void]$sb.Append('\');  $i += 2; continue }
        }
        [void]$sb.Append($ch)
        $i++
    }
    return $sb.ToString()
}

function Parse-SequenceTsvContent {
    param([string]$Content)
    $groups = New-Object System.Collections.ArrayList
    if ([string]::IsNullOrWhiteSpace($Content)) { return @() }
    $lines = $Content -split "`r?`n"
    foreach ($rawLine in $lines) {
        if ([string]::IsNullOrWhiteSpace($rawLine)) { continue }
        $cols = $rawLine -split "`t"
        if ($cols.Count -eq 0) { continue }
        $groupName = $cols[0].Trim()
        if (-not $groupName) { continue }
        $steps = New-Object System.Collections.ArrayList
        for ($i = 1; $i -lt $cols.Count; $i++) {
            $cell = $cols[$i].TrimEnd("`r")
            if ($cell.Length -eq 0) { continue }
            if ($cell.StartsWith(':') -and -not $cell.StartsWith('::')) {
                $cmd = $cell.Trim()
                if ($cmd.Length -gt 1) { [void]$steps.Add($cmd) }
            } else {
                [void]$steps.Add($cell)
            }
        }
        [void]$groups.Add([pscustomobject]@{
            name  = $groupName
            steps = @($steps.ToArray())
        })
    }
    return @($groups.ToArray())
}

function Load-SequenceTsv {
    param([string]$Path, [bool]$Silent = $false)
    Stop-SeqAutoRun
    $script:seqGroups = @()
    $script:seqGroupIndex = 0
    $script:seqStepIndex = 0
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        Update-Hud
        if (-not $Silent -and $Path) { Show-Balloon "TSV 文件不存在: $Path" 'warn' }
        return $false
    }
    try {
        $raw = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
        $script:seqGroups = @(Parse-SequenceTsvContent $raw)
        Update-Hud
        if (-not $Silent) { Show-Balloon "已加载 TSV：共 $($script:seqGroups.Count) 组" 'info' }
        return $true
    } catch {
        Write-Log "读取 TSV 失败: $($_.Exception.ToString())"
        Update-Hud
        if (-not $Silent) { Show-Balloon "读取 TSV 失败: $($_.Exception.Message)" 'error' }
        return $false
    }
}

function Invoke-SequenceToken {
    param([string]$Token)
    if ($null -eq $Token -or $Token.Length -eq 0) { return }
    # 1) 单冒号开头（非 ::）= 内置操作指令（大小写不敏感）
    if ($Token.StartsWith(':') -and -not $Token.StartsWith('::')) {
        $cmd = $Token.Substring(1).Trim()
        $upper = $cmd.ToUpperInvariant()
        switch ($upper) {
            'UP'        { [ScreenshotTool.InputService]::SendKeyWithWait(0x26); return }
            'DOWN'      { [ScreenshotTool.InputService]::SendKeyWithWait(0x28); return }
            'LEFT'      { [ScreenshotTool.InputService]::SendKeyWithWait(0x25); return }
            'RIGHT'     { [ScreenshotTool.InputService]::SendKeyWithWait(0x27); return }
            'TAB'       { [ScreenshotTool.InputService]::SendKeyWithWait(0x09); return }
            'ENTER'     { [ScreenshotTool.InputService]::SendKeyWithWait(0x0D); return }
            'RETURN'    { [ScreenshotTool.InputService]::SendKeyWithWait(0x0D); return }
            'SPACE'     { [ScreenshotTool.InputService]::SendKeyWithWait(0x20); return }
            'PASTE'     { [ScreenshotTool.InputService]::SendPaste(); return }
            'FULL'      { Invoke-CaptureFullScreen; return }
            'WIN'       { Invoke-CaptureWindow; return }
            'REC_START' { Start-BatchRecord; return }
            'REC_END'   { Stop-BatchRecord; return }
        }
        if ($cmd -match '^(?i)REGION:(.+)$') {
            Invoke-CaptureRegionByTarget -Target $Matches[1]
            return
        }
        Write-Log "未知序列指令: $Token"
        Show-Balloon "未知序列指令: $Token" 'warn'
        return
    }
    # 2) 普通文本粘贴：若以 :: 开头则去掉首个冒号；支持 \n / \t / \\ 转义
    $rawText = if ($Token.StartsWith('::')) { $Token.Substring(1) } else { $Token }
    $text = Unescape-PasteText $rawText
    if (-not [ScreenshotTool.InputService]::PasteText($text)) {
        Show-Balloon '粘贴文本失败（剪贴板被占用）' 'warn'
    }
}

function Invoke-SeqPrevGroup {
    Stop-SeqAutoRun
    $groups = @($script:seqGroups)
    if ($groups.Count -eq 0) { Show-Balloon '尚未加载 TSV 按键序列' 'warn'; return }
    $script:seqGroupIndex = ($script:seqGroupIndex - 1 + $groups.Count) % $groups.Count
    $script:seqStepIndex = 0
    Update-Hud
}

function Invoke-SeqNextGroup {
    Stop-SeqAutoRun
    $groups = @($script:seqGroups)
    if ($groups.Count -eq 0) { Show-Balloon '尚未加载 TSV 按键序列' 'warn'; return }
    $script:seqGroupIndex = ($script:seqGroupIndex + 1) % $groups.Count
    $script:seqStepIndex = 0
    Update-Hud
}

function Invoke-SeqPrevStep {
    Stop-SeqAutoRun
    $groups = @($script:seqGroups)
    if ($groups.Count -eq 0) { Show-Balloon '尚未加载 TSV 按键序列' 'warn'; return }
    if ($script:seqStepIndex -gt 0) {
        $script:seqStepIndex--
    }
    Update-Hud
}

function Invoke-SeqNextStep {
    $groups = @($script:seqGroups)
    if ($groups.Count -eq 0) { Show-Balloon '尚未加载 TSV 按键序列' 'warn'; return }
    $g = $groups[$script:seqGroupIndex]
    $steps = @($g.steps)
    if ($script:seqStepIndex -ge $steps.Count) {
        Show-Balloon "组 [$($g.name)] 已执行完毕" 'info'
        Update-Hud
        return $false
    }
    $tok = $steps[$script:seqStepIndex]
    $script:seqStepIndex++
    Update-Hud
    Invoke-SequenceToken -Token $tok
    return ($script:seqStepIndex -lt $steps.Count)
}

function Stop-SeqAutoRun {
    param([string]$Notice = '')
    if ($script:autoTimer) {
        $script:autoTimer.Stop()
    }
    if ($script:autoRunning) {
        $script:autoRunning = $false
        if ($script:HotkeyForm -and -not $script:HotkeyForm.IsDisposed) {
            $script:HotkeyForm.UnapplyHotkey(29)
        }
        Update-Hud
        if ($Notice) { Show-Balloon $Notice 'info' }
    }
}

function Toggle-SeqAutoRun {
    if ($script:autoRunning) {
        Stop-SeqAutoRun '已停止自动执行'
        return
    }
    $groups = @($script:seqGroups)
    if ($groups.Count -eq 0) { Show-Balloon '尚未加载 TSV 按键序列' 'warn'; return }
    $g = $groups[$script:seqGroupIndex]
    if (@($g.steps).Count -eq 0) { Show-Balloon "组 [$($g.name)] 无操作步骤" 'warn'; return }
    if ($script:seqStepIndex -ge @($g.steps).Count) {
        $script:seqStepIndex = 0
    }
    $script:autoRunning = $true
    # 自动执行期间临时注册 Esc（ID=29）作为全局急停键（若冲突则静默忽略，仍可用启停键停止）
    if ($script:HotkeyForm -and -not $script:HotkeyForm.IsDisposed) {
        [void]$script:HotkeyForm.ApplyHotkey(29, 0, 0x1B)
    }
    Update-Hud
    if (-not $script:autoTimer) {
        $script:autoTimer = New-Object System.Windows.Forms.Timer
        $script:autoTimer.Add_Tick({
            if (-not $script:autoRunning) {
                $script:autoTimer.Stop()
                return
            }
            $script:autoTimer.Stop()
            try {
                $hasMore = Invoke-SeqNextStep
                if ($script:autoRunning -and $hasMore) {
                    $script:autoTimer.Interval = [Math]::Max(50, [int]$script:Config.sequence.autoIntervalMs)
                    $script:autoTimer.Start()
                } else {
                    Stop-SeqAutoRun '本组自动执行完成'
                }
            } catch {
                Write-Log "自动执行异常: $($_.Exception.ToString())"
                Stop-SeqAutoRun "自动执行出错已停止: $($_.Exception.Message)"
            }
        })
    }
    # 首次启动留 200ms 给用户松开触发键，随后按固定间隔运行
    $script:autoTimer.Interval = 200
    $script:autoTimer.Start()
}

# ============================================================
# 热键统一分发
# ============================================================
function Invoke-HotkeyAction {
    param([int]$Id)
    switch ($Id) {
        1  { Invoke-CaptureFullScreen; return }
        2  { Invoke-CaptureWindow; return }
        10 { Start-BatchRecord; return }
        11 { Stop-BatchRecord; return }
        20 { Invoke-SeqPrevGroup; return }
        21 { Invoke-SeqNextGroup; return }
        22 { Invoke-SeqPrevStep; return }
        23 { Invoke-SeqNextStep | Out-Null; return }
        24 { Toggle-SeqAutoRun; return }
        29 { Stop-SeqAutoRun '已按 Esc 急停自动执行'; return }
    }
    if ($Id -ge 100) { Invoke-CaptureRegion -Index ($Id - 100); return }
    Write-Log "未知热键 id: $Id"
}

function Get-AllStaticHotkeyEntries {
    param($Cfg)
    return @(
        @{ id = 1;  label = '全屏截图';   str = $Cfg.hotkeys.fullScreen }
        @{ id = 2;  label = '窗口截图';   str = $Cfg.hotkeys.window }
        @{ id = 10; label = '开始记录';   str = $Cfg.batch.startHotkey }
        @{ id = 11; label = '结束记录';   str = $Cfg.batch.endHotkey }
        @{ id = 20; label = '上一组';     str = $Cfg.sequence.hotkeys.prevGroup }
        @{ id = 21; label = '下一组';     str = $Cfg.sequence.hotkeys.nextGroup }
        @{ id = 22; label = '上一个';     str = $Cfg.sequence.hotkeys.prevStep }
        @{ id = 23; label = '下一个';     str = $Cfg.sequence.hotkeys.nextStep }
        @{ id = 24; label = '自动执行';   str = $Cfg.sequence.hotkeys.autoToggle }
    )
}

# ============================================================
# 托盘
# ============================================================
function New-TrayIcon {
    $bmp = New-Object System.Drawing.Bitmap(16, 16, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $body = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(52, 120, 216))
    $lens = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $core = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(30, 80, 145))
    try {
        $g.Clear([System.Drawing.Color]::Transparent)
        $g.FillRectangle($body, 2, 4, 12, 9)
        $g.FillRectangle($body, 5, 2, 4, 2)
        $g.FillEllipse($lens, 5, 6, 6, 5)
        $g.FillEllipse($core, 6, 7, 4, 3)
    } finally {
        $core.Dispose()
        $lens.Dispose()
        $body.Dispose()
        $g.Dispose()
    }
    $hIcon = $bmp.GetHicon()
    $script:trayBitmap = $bmp
    $script:trayHicon = $hIcon
    $icon = [System.Drawing.Icon]::FromHandle($hIcon)

    $script:notifyIcon = New-Object System.Windows.Forms.NotifyIcon
    $script:notifyIcon.Icon = $icon
    $script:notifyIcon.Text = '截图工具'
    $script:notifyIcon.Visible = $true
    $script:notifyIcon.add_DoubleClick({ Show-SettingsGUI })
    Build-TrayMenu
}

function Build-TrayMenu {
    $oldMenu = $script:notifyIcon.ContextMenuStrip
    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    $menu.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)

    $fullLabel = '截取全屏'
    if ($script:Config.hotkeys.fullScreen) { $fullLabel += " ($($script:Config.hotkeys.fullScreen))" }
    $winLabel = '截取当前窗口'
    if ($script:Config.hotkeys.window) { $winLabel += " ($($script:Config.hotkeys.window))" }

    $mFull   = New-Object System.Windows.Forms.ToolStripMenuItem($fullLabel)
    $mWin    = New-Object System.Windows.Forms.ToolStripMenuItem($winLabel)
    $mRegion = New-Object System.Windows.Forms.ToolStripMenuItem('截取区域')
    $regions = @($script:Config.regions)
    for ($i = 0; $i -lt $regions.Count; $i++) {
        $reg = $regions[$i]
        $label = $reg.name
        if ($reg.hotkey) { $label += " ($($reg.hotkey))" }
        $item = New-Object System.Windows.Forms.ToolStripMenuItem($label)
        $item.Tag = $i
        $item.Add_Click({ param($s, $e) Invoke-CaptureRegion -Index ([int]$s.Tag) })
        [void]$mRegion.DropDownItems.Add($item)
    }
    if ($regions.Count -eq 0) {
        $empty = New-Object System.Windows.Forms.ToolStripMenuItem('（无区域，请在设置中添加）')
        $empty.Enabled = $false
        [void]$mRegion.DropDownItems.Add($empty)
    }

    # 多图贴 Excel 子菜单
    $mBatch = New-Object System.Windows.Forms.ToolStripMenuItem('多图贴 Excel')
    $mRecStart = New-Object System.Windows.Forms.ToolStripMenuItem(('开始记录' + $(if ($script:Config.batch.startHotkey) { " ($($script:Config.batch.startHotkey))" } else { '' })))
    $mRecEnd   = New-Object System.Windows.Forms.ToolStripMenuItem(('结束记录并写入剪贴板' + $(if ($script:Config.batch.endHotkey) { " ($($script:Config.batch.endHotkey))" } else { '' })))
    $mRecCancel = New-Object System.Windows.Forms.ToolStripMenuItem('取消当前记录')
    $mRecStart.Add_Click({ Start-BatchRecord })
    $mRecEnd.Add_Click({ Stop-BatchRecord })
    $mRecCancel.Add_Click({ Cancel-BatchRecord })
    [void]$mBatch.DropDownItems.Add($mRecStart)
    [void]$mBatch.DropDownItems.Add($mRecEnd)
    [void]$mBatch.DropDownItems.Add($mRecCancel)
    [void]$mBatch.DropDownItems.Add((New-Object System.Windows.Forms.ToolStripSeparator))

    $mHistory = New-Object System.Windows.Forms.ToolStripMenuItem('历史记录（点击重复制到剪贴板）')
    $histDirs = @(Get-BatchHistoryDirs)
    if ($histDirs.Count -eq 0) {
        $emptyHist = New-Object System.Windows.Forms.ToolStripMenuItem('（暂无历史记录）')
        $emptyHist.Enabled = $false
        [void]$mHistory.DropDownItems.Add($emptyHist)
    } else {
        # 最新在前，托盘最多展示最近 30 条
        [Array]::Reverse($histDirs)
        $showMax = [Math]::Min(30, $histDirs.Count)
        for ($i = 0; $i -lt $showMax; $i++) {
            $hd = $histDirs[$i]
            $imgCount = @(Get-ChildItem -LiteralPath $hd.FullName -Filter '*.png' -File -ErrorAction SilentlyContinue).Count
            $hItem = New-Object System.Windows.Forms.ToolStripMenuItem("$($hd.Name)（${imgCount} 张）")
            $hItem.Tag = $hd.FullName
            $hItem.Add_Click({ param($s, $e) Copy-BatchFolderToClipboard -FolderPath ([string]$s.Tag) })
            [void]$mHistory.DropDownItems.Add($hItem)
        }
    }
    $mOpenTemp = New-Object System.Windows.Forms.ToolStripMenuItem('打开历史目录 (temp)')
    $mOpenTemp.Add_Click({
        if (-not (Test-Path -LiteralPath $script:BatchRoot -PathType Container)) {
            New-Item -ItemType Directory -Path $script:BatchRoot -Force | Out-Null
        }
        Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$($script:BatchRoot)`""
    })
    [void]$mBatch.DropDownItems.Add($mHistory)
    [void]$mBatch.DropDownItems.Add($mOpenTemp)

    # 按键序列子菜单
    $mSeq = New-Object System.Windows.Forms.ToolStripMenuItem('按键序列')
    $mSeqReload = New-Object System.Windows.Forms.ToolStripMenuItem('重新加载 TSV 文件')
    $mSeqAuto   = New-Object System.Windows.Forms.ToolStripMenuItem(('开始/停止自动执行' + $(if ($script:Config.sequence.hotkeys.autoToggle) { " ($($script:Config.sequence.hotkeys.autoToggle))" } else { '' })))
    $mSeqHud    = New-Object System.Windows.Forms.ToolStripMenuItem('显示/隐藏状态悬浮条')
    $mSeqReload.Add_Click({ Load-SequenceTsv -Path $script:Config.sequence.tsvPath | Out-Null })
    $mSeqAuto.Add_Click({ Toggle-SeqAutoRun })
    $mSeqHud.Add_Click({
        $script:Config.sequence.showHud = -not [bool]$script:Config.sequence.showHud
        try { Save-Config } catch {}
        Update-Hud
    })
    [void]$mSeq.DropDownItems.Add($mSeqReload)
    [void]$mSeq.DropDownItems.Add($mSeqAuto)
    [void]$mSeq.DropDownItems.Add($mSeqHud)

    $mSep  = New-Object System.Windows.Forms.ToolStripSeparator
    $mSet  = New-Object System.Windows.Forms.ToolStripMenuItem('设置…')
    $mExit = New-Object System.Windows.Forms.ToolStripMenuItem('退出')
    $mFull.Add_Click({ Invoke-CaptureFullScreen })
    $mWin.Add_Click({ Invoke-CaptureWindowDelayed })
    $mSet.Add_Click({ Show-SettingsGUI })
    $mExit.Add_Click({
        Stop-SeqAutoRun
        if ($script:SettingsForm -and -not $script:SettingsForm.IsDisposed) { $script:SettingsForm.Close() }
        $script:HotkeyForm.Close()
    })

    [void]$menu.Items.Add($mFull)
    [void]$menu.Items.Add($mWin)
    [void]$menu.Items.Add($mRegion)
    [void]$menu.Items.Add($mBatch)
    [void]$menu.Items.Add($mSeq)
    [void]$menu.Items.Add($mSep)
    [void]$menu.Items.Add($mSet)
    [void]$menu.Items.Add($mExit)
    $script:notifyIcon.ContextMenuStrip = $menu
    if ($oldMenu) { $oldMenu.Dispose() }
}

# ============================================================
# 设置 GUI（DPI 自适应 + 三标签页 TabControl）
# ============================================================
function S {
    param([int]$Px)
    return [int][Math]::Round($Px * $script:dpiScale)
}

function New-FormLabel {
    param([string]$Text, [int]$X, [int]$Y, [int]$Width = 100, [int]$Height = 24, [bool]$Gray = $false)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.Location = New-Object System.Drawing.Point((S $X), (S $Y))
    $l.Size = New-Object System.Drawing.Size((S $Width), (S $Height))
    $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    if ($Gray) { $l.ForeColor = [System.Drawing.Color]::DimGray }
    return $l
}

function New-HotkeyBox {
    param([string]$InitialText)
    $box = New-Object System.Windows.Forms.TextBox
    $box.ReadOnly = $true
    $box.BackColor = [System.Drawing.SystemColors]::Window
    $box.Text = $InitialText
    $p = ConvertFrom-HotkeyString $InitialText
    $box.Tag = if ($p) { "$($p.Mods),$($p.Vk)" } else { '' }

    # 键盘录入（允许单键与组合键；无修饰键按 Backspace/Delete 清空）
    $box.Add_KeyDown({
        param($s, $e)
        $e.SuppressKeyPress = $true
        $mods = [uint32]0
        if ($e.Control) { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_CONTROL }
        if ($e.Alt)     { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_ALT }
        if ($e.Shift)   { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_SHIFT }
        if ([ScreenshotTool.CaptureService]::IsWinKeyDown()) {
            $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_WIN
        }
        $main = [int]$e.KeyCode -band 0xFFFF
        if ($mods -eq 0 -and ($e.KeyCode -eq [System.Windows.Forms.Keys]::Back -or $e.KeyCode -eq [System.Windows.Forms.Keys]::Delete)) {
            $s.Tag = ''; $s.Text = ''; return
        }
        if ($main -in @(0x10, 0x11, 0x12, 0x5B, 0x5C, 0xA0, 0xA1, 0xA2, 0xA3, 0xA4, 0xA5)) { return }
        $s.Tag = "$mods,$main"
        $s.Text = ConvertTo-HotkeyString $mods $main
    })

    # 鼠标侧键录入（XButton1 / XButton2，支持单键或配合 Ctrl/Alt/Shift/Win）
    $box.Add_MouseDown({
        param($s, $e)
        $vk = 0
        if ($e.Button -eq [System.Windows.Forms.MouseButtons]::XButton1) { $vk = [int][ScreenshotTool.NativeMethods]::VK_XBUTTON1 }
        elseif ($e.Button -eq [System.Windows.Forms.MouseButtons]::XButton2) { $vk = [int][ScreenshotTool.NativeMethods]::VK_XBUTTON2 }
        if ($vk -eq 0) { return }
        $s.Focus() | Out-Null
        $mods = [uint32]0
        $km = [System.Windows.Forms.Control]::ModifierKeys
        if (($km -band [System.Windows.Forms.Keys]::Control) -ne 0) { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_CONTROL }
        if (($km -band [System.Windows.Forms.Keys]::Alt) -ne 0)     { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_ALT }
        if (($km -band [System.Windows.Forms.Keys]::Shift) -ne 0)   { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_SHIFT }
        if ([ScreenshotTool.CaptureService]::IsWinKeyDown())        { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_WIN }
        $s.Tag = "$mods,$vk"
        $s.Text = ConvertTo-HotkeyString $mods $vk
    })
    return $box
}

function Set-NumValue {
    param($ctrl, $val)
    $ctrl.Value = [Math]::Max([decimal]$ctrl.Minimum, [Math]::Min([decimal]$ctrl.Maximum, [decimal]$val))
}

function Format-RegionListLabel {
    param($Region)
    $label = $Region.name
    if ($Region.hotkey) { $label += " ($($Region.hotkey))" }
    return $label
}

function Update-FilenamePreview {
    if (-not $script:lblFilenamePreview) { return }
    $prefix = $script:txtPrefix.Text.Trim()
    if (-not $prefix) { $prefix = 'shot' }
    $ext = if ($script:comboFormat.SelectedItem) { $script:comboFormat.SelectedItem.ToString().ToLower() } else { 'png' }
    $pad = [int]$script:numPad.Value
    $num = (1).ToString("D$pad")
    $script:lblFilenamePreview.Text = "示例: ${prefix}_${num}.${ext}"
}

function Update-SaveFileFields {
    $en = $script:chkSaveFile.Checked
    $script:txtDir.Enabled = $en
    $script:btnBrowse.Enabled = $en
    $script:btnOpenDir.Enabled = $en
    $script:txtPrefix.Enabled = $en
    $script:lblFilenamePreview.Enabled = $en
    $script:comboFormat.Enabled = $en
    $script:trackQuality.Enabled = $en -and ($script:comboFormat.SelectedItem.ToString() -ieq 'JPG')
    $script:lblQualityVal.Enabled = $script:trackQuality.Enabled
    $script:numPad.Enabled = $en
}

function Update-RegionSizeLabel {
    if (-not $script:lblRegionSize) { return }
    if ($script:listRegions.SelectedIndex -lt 0 -or @($script:editRegions).Count -eq 0) {
        $script:lblRegionSize.ForeColor = [System.Drawing.Color]::DimGray
        $script:lblRegionSize.Text = '请点击「添加区域」创建截图区域。'
        return
    }
    $w = [int]$script:numX2.Value - [int]$script:numX1.Value
    $h = [int]$script:numY2.Value - [int]$script:numY1.Value
    if ($w -gt 0 -and $h -gt 0) {
        $script:lblRegionSize.ForeColor = [System.Drawing.Color]::DimGray
        $script:lblRegionSize.Text = "物理像素尺寸：${w} × ${h}（要求 右下角 > 左上角）"
    } else {
        $script:lblRegionSize.ForeColor = [System.Drawing.Color]::Firebrick
        $script:lblRegionSize.Text = "坐标无效：右下角必须大于左上角（当前 ${w} × ${h}）"
    }
}

function Update-RegionEditorState {
    $hasSelection = ($script:listRegions.SelectedIndex -ge 0 -and @($script:editRegions).Count -gt 0)
    $script:btnDelRegion.Enabled = $hasSelection
    if ($script:btnPickRegion) { $script:btnPickRegion.Enabled = $hasSelection }
    $script:txtRegionName.Enabled = $hasSelection
    $script:boxRegionHotkey.Enabled = $hasSelection
    $script:numX1.Enabled = $hasSelection
    $script:numY1.Enabled = $hasSelection
    $script:numX2.Enabled = $hasSelection
    $script:numY2.Enabled = $hasSelection
    if (-not $hasSelection) {
        $script:syncingRegions = $true
        try {
            $script:txtRegionName.Text = ''
            $script:boxRegionHotkey.Tag = ''
            $script:boxRegionHotkey.Text = ''
            Set-NumValue $script:numX1 0
            Set-NumValue $script:numY1 0
            Set-NumValue $script:numX2 0
            Set-NumValue $script:numY2 0
        } finally {
            $script:syncingRegions = $false
        }
    }
    Update-RegionSizeLabel
}

function Refresh-RegionList {
    param([int]$SelectIndex = 0)
    $script:syncingRegions = $true
    try {
        $script:listRegions.Items.Clear()
        foreach ($reg in @($script:editRegions)) {
            [void]$script:listRegions.Items.Add((Format-RegionListLabel $reg))
        }
        $count = $script:listRegions.Items.Count
        if ($count -gt 0) {
            if ($SelectIndex -lt 0) { $SelectIndex = 0 }
            if ($SelectIndex -ge $count) { $SelectIndex = $count - 1 }
            $script:listRegions.SelectedIndex = $SelectIndex
        } else {
            $script:listRegions.SelectedIndex = -1
        }
    } finally {
        $script:syncingRegions = $false
    }
    if ($script:listRegions.SelectedIndex -ge 0) {
        Load-RegionFields $script:listRegions.SelectedIndex
    }
    Update-RegionEditorState
}

function Load-RegionFields {
    param([int]$Index)
    if ($Index -lt 0 -or $Index -ge @($script:editRegions).Count) {
        Update-RegionEditorState
        return
    }
    $script:syncingRegions = $true
    try {
        $reg = $script:editRegions[$Index]
        $script:txtRegionName.Text = $reg.name
        Set-NumValue $script:numX1 $reg.x1
        Set-NumValue $script:numY1 $reg.y1
        Set-NumValue $script:numX2 $reg.x2
        Set-NumValue $script:numY2 $reg.y2
        $box = $script:boxRegionHotkey
        $p = ConvertFrom-HotkeyString $reg.hotkey
        $box.Tag = if ($p) { "$($p.Mods),$($p.Vk)" } else { '' }
        $box.Text = $reg.hotkey
    } finally {
        $script:syncingRegions = $false
    }
    Update-RegionEditorState
}

function Sync-RegionFields {
    param([int]$Index)
    if ($script:syncingRegions) { return }
    if ($Index -lt 0 -or $Index -ge @($script:editRegions).Count) { return }
    $script:syncingRegions = $true
    try {
        $reg = $script:editRegions[$Index]
        $newName = $script:txtRegionName.Text.Trim()
        $reg.name = if ($newName) { $newName } else { "区域$($Index + 1)" }
        $reg.x1 = [int]$script:numX1.Value
        $reg.y1 = [int]$script:numY1.Value
        $reg.x2 = [int]$script:numX2.Value
        $reg.y2 = [int]$script:numY2.Value
        if ($script:boxRegionHotkey.Tag) {
            $parts = $script:boxRegionHotkey.Tag -split ','
            $reg.hotkey = ConvertTo-HotkeyString ([uint32]$parts[0]) ([uint32]$parts[1])
        } else {
            $reg.hotkey = ''
        }
        $newLabel = Format-RegionListLabel $reg
        if ($Index -lt $script:listRegions.Items.Count -and $script:listRegions.Items[$Index] -ne $newLabel) {
            $script:listRegions.Items[$Index] = $newLabel
        }
    } finally {
        $script:syncingRegions = $false
    }
    Update-RegionSizeLabel
}

function Get-HotkeyBoxString {
    param($Box)
    if ($Box -and $Box.Tag) {
        $parts = $Box.Tag -split ','
        return ConvertTo-HotkeyString ([uint32]$parts[0]) ([uint32]$parts[1])
    }
    return ''
}

function Show-SettingsGUI {
    if ($script:SettingsForm -and -not $script:SettingsForm.IsDisposed -and $script:SettingsForm.Visible) {
        $script:SettingsForm.Activate()
        return
    }
    if ($script:SettingsForm -and -not $script:SettingsForm.IsDisposed) {
        $script:SettingsForm.Dispose()
        $script:SettingsForm = $null
    }

    Stop-SeqAutoRun
    if ($script:HotkeyForm -and -not $script:HotkeyForm.IsDisposed) {
        $script:HotkeyForm.SuspendMouseHook = $true
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = '截图与序列工具设置'
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $form.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)

    $gDpi = $form.CreateGraphics()
    try { $script:dpiScale = [double]$gDpi.DpiX / 96.0 } finally { $gDpi.Dispose() }
    if ($script:dpiScale -lt 1.0) { $script:dpiScale = 1.0 }

    $form.ClientSize = New-Object System.Drawing.Size((S 610), (S 636))
    $script:SettingsForm = $form

    $script:editRegions = @($script:Config.regions | ForEach-Object { Copy-Region $_ })
    $script:syncingRegions = $false

    $tabMain = New-Object System.Windows.Forms.TabControl
    $tabMain.Location = New-Object System.Drawing.Point((S 12), (S 12))
    $tabMain.Size = New-Object System.Drawing.Size((S 586), (S 568))
    $form.Controls.Add($tabMain)

    $tabBasic = New-Object System.Windows.Forms.TabPage('基础与截图')
    $tabBatch = New-Object System.Windows.Forms.TabPage('多图贴 Excel')
    $tabSeq   = New-Object System.Windows.Forms.TabPage('按键序列')
    $tabBasic.UseVisualStyleBackColor = $true
    $tabBatch.UseVisualStyleBackColor = $true
    $tabSeq.UseVisualStyleBackColor = $true
    [void]$tabMain.TabPages.Add($tabBasic)
    [void]$tabMain.TabPages.Add($tabBatch)
    [void]$tabMain.TabPages.Add($tabSeq)

    # ============================================================
    # Tab 1：基础与截图
    # ============================================================
    $grpSave = New-Object System.Windows.Forms.GroupBox
    $grpSave.Text = '基本与保存设置'
    $grpSave.Location = New-Object System.Drawing.Point((S 10), (S 10))
    $grpSave.Size = New-Object System.Drawing.Size((S 548), (S 194))
    $tabBasic.Controls.Add($grpSave)

    $script:chkSaveFile = New-Object System.Windows.Forms.CheckBox
    $script:chkSaveFile.Text = '保存图片到文件夹（关闭则仅复制到剪切板）'
    $script:chkSaveFile.Location = New-Object System.Drawing.Point((S 14), (S 22))
    $script:chkSaveFile.Size = New-Object System.Drawing.Size((S 520), (S 24))
    $script:chkSaveFile.Checked = [bool]$script:Config.saveToFile
    $script:chkSaveFile.Add_CheckedChanged({ Update-SaveFileFields })
    $grpSave.Controls.Add($script:chkSaveFile)

    $script:chkBalloon = New-Object System.Windows.Forms.CheckBox
    $script:chkBalloon.Text = '截图后显示气泡提示（关闭可静默截图）'
    $script:chkBalloon.Location = New-Object System.Drawing.Point((S 14), (S 48))
    $script:chkBalloon.Size = New-Object System.Drawing.Size((S 520), (S 24))
    $script:chkBalloon.Checked = [bool]$script:Config.showBalloon
    $grpSave.Controls.Add($script:chkBalloon)

    $grpSave.Controls.Add((New-FormLabel '保存目录:' 14 82 86 24))
    $script:txtDir = New-Object System.Windows.Forms.TextBox
    $script:txtDir.Location = New-Object System.Drawing.Point((S 106), (S 81))
    $script:txtDir.Size = New-Object System.Drawing.Size((S 280), (S 24))
    $script:txtDir.Text = $script:Config.saveDir
    $grpSave.Controls.Add($script:txtDir)

    $script:btnBrowse = New-Object System.Windows.Forms.Button
    $script:btnBrowse.Text = '浏览…'
    $script:btnBrowse.Location = New-Object System.Drawing.Point((S 394), (S 80))
    $script:btnBrowse.Size = New-Object System.Drawing.Size((S 66), (S 26))
    $script:btnBrowse.Add_Click({
        $d = New-Object System.Windows.Forms.FolderBrowserDialog
        $d.Description = '选择截图保存目录'
        if (Test-Path -LiteralPath $script:txtDir.Text) { $d.SelectedPath = $script:txtDir.Text }
        try {
            if ($d.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                $script:txtDir.Text = $d.SelectedPath
            }
        } finally { $d.Dispose() }
    })
    $grpSave.Controls.Add($script:btnBrowse)

    $script:btnOpenDir = New-Object System.Windows.Forms.Button
    $script:btnOpenDir.Text = '打开'
    $script:btnOpenDir.Location = New-Object System.Drawing.Point((S 468), (S 80))
    $script:btnOpenDir.Size = New-Object System.Drawing.Size((S 66), (S 26))
    $script:btnOpenDir.Add_Click({
        $dir = $script:txtDir.Text.Trim()
        if ($dir -and (Test-Path -LiteralPath $dir -PathType Container)) {
            Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$dir`""
        } else {
            [void][System.Windows.Forms.MessageBox]::Show('目录不存在，请先检查路径或保存创建。', '截图工具')
        }
    })
    $grpSave.Controls.Add($script:btnOpenDir)

    $grpSave.Controls.Add((New-FormLabel '文件名前缀:' 14 116 86 24))
    $script:txtPrefix = New-Object System.Windows.Forms.TextBox
    $script:txtPrefix.Location = New-Object System.Drawing.Point((S 106), (S 115))
    $script:txtPrefix.Size = New-Object System.Drawing.Size((S 140), (S 24))
    $script:txtPrefix.Text = $script:Config.prefix
    $script:txtPrefix.Add_TextChanged({ Update-FilenamePreview })
    $grpSave.Controls.Add($script:txtPrefix)

    $script:lblFilenamePreview = New-FormLabel '' 258 116 276 24 $true
    $grpSave.Controls.Add($script:lblFilenamePreview)

    $grpSave.Controls.Add((New-FormLabel '图片格式:' 14 150 86 24))
    $script:comboFormat = New-Object System.Windows.Forms.ComboBox
    $script:comboFormat.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:comboFormat.Location = New-Object System.Drawing.Point((S 106), (S 149))
    $script:comboFormat.Size = New-Object System.Drawing.Size((S 80), (S 24))
    [void]$script:comboFormat.Items.Add('PNG')
    [void]$script:comboFormat.Items.Add('JPG')
    $script:comboFormat.SelectedItem = if ($script:Config.format -ieq 'jpg') { 'JPG' } else { 'PNG' }
    $grpSave.Controls.Add($script:comboFormat)

    $grpSave.Controls.Add((New-FormLabel 'JPG 质量:' 198 150 68 24))
    $script:trackQuality = New-Object System.Windows.Forms.TrackBar
    $script:trackQuality.AutoSize = $false
    $script:trackQuality.Minimum = 10; $script:trackQuality.Maximum = 100
    $script:trackQuality.SmallChange = 5; $script:trackQuality.LargeChange = 10
    $script:trackQuality.TickFrequency = 10
    $script:trackQuality.Location = New-Object System.Drawing.Point((S 268), (S 150))
    $script:trackQuality.Size = New-Object System.Drawing.Size((S 112), (S 24))
    $v = [int]$script:Config.jpgQuality; if ($v -lt 10) { $v = 10 }; if ($v -gt 100) { $v = 100 }
    $script:trackQuality.Value = $v
    $grpSave.Controls.Add($script:trackQuality)

    $script:lblQualityVal = New-FormLabel "$($script:trackQuality.Value)%" 384 150 42 24
    $grpSave.Controls.Add($script:lblQualityVal)
    $script:trackQuality.Add_Scroll({ param($s, $e) $script:lblQualityVal.Text = "$($s.Value)%" })
    $script:comboFormat.Add_SelectedIndexChanged({
        $isJpg = ($script:comboFormat.SelectedItem.ToString() -ieq 'JPG')
        $script:trackQuality.Enabled = $script:chkSaveFile.Checked -and $isJpg
        $script:lblQualityVal.Enabled = $script:trackQuality.Enabled
        Update-FilenamePreview
    })

    $grpSave.Controls.Add((New-FormLabel '补零:' 434 150 38 24))
    $script:numPad = New-Object System.Windows.Forms.NumericUpDown
    $script:numPad.Location = New-Object System.Drawing.Point((S 476), (S 149))
    $script:numPad.Size = New-Object System.Drawing.Size((S 58), (S 24))
    $script:numPad.Minimum = 1; $script:numPad.Maximum = 6
    $script:numPad.Value = [int]$script:Config.padWidth
    $script:numPad.Add_ValueChanged({ Update-FilenamePreview })
    $grpSave.Controls.Add($script:numPad)

    $grpHotkeys = New-Object System.Windows.Forms.GroupBox
    $grpHotkeys.Text = '截图全局热键'
    $grpHotkeys.Location = New-Object System.Drawing.Point((S 10), (S 212))
    $grpHotkeys.Size = New-Object System.Drawing.Size((S 548), (S 92))
    $tabBasic.Controls.Add($grpHotkeys)

    $script:HotkeyBoxes = @{}
    $grpHotkeys.Controls.Add((New-FormLabel '全屏热键:' 14 24 86 24))
    $script:HotkeyBoxes.fullScreen = New-HotkeyBox ($script:Config.hotkeys.fullScreen)
    $script:HotkeyBoxes.fullScreen.Location = New-Object System.Drawing.Point((S 106), (S 23))
    $script:HotkeyBoxes.fullScreen.Size = New-Object System.Drawing.Size((S 196), (S 24))
    $grpHotkeys.Controls.Add($script:HotkeyBoxes.fullScreen)

    $grpHotkeys.Controls.Add((New-FormLabel '窗口热键:' 14 56 86 24))
    $script:HotkeyBoxes.window = New-HotkeyBox ($script:Config.hotkeys.window)
    $script:HotkeyBoxes.window.Location = New-Object System.Drawing.Point((S 106), (S 55))
    $script:HotkeyBoxes.window.Size = New-Object System.Drawing.Size((S 196), (S 24))
    $grpHotkeys.Controls.Add($script:HotkeyBoxes.window)

    $grpHotkeys.Controls.Add((New-FormLabel ("单击后按单键、组合键或鼠标侧键；`r`n按退格键 / Delete 清空禁用。") 314 22 220 58 $true))

    $grpRegions = New-Object System.Windows.Forms.GroupBox
    $grpRegions.Text = '固定区域（可配置多个，各自绑定热键）'
    $grpRegions.Location = New-Object System.Drawing.Point((S 10), (S 312))
    $grpRegions.Size = New-Object System.Drawing.Size((S 548), (S 212))
    $tabBasic.Controls.Add($grpRegions)

    $script:listRegions = New-Object System.Windows.Forms.ListBox
    $script:listRegions.Location = New-Object System.Drawing.Point((S 14), (S 22))
    $script:listRegions.Size = New-Object System.Drawing.Size((S 416), (S 88))
    $script:listRegions.Add_SelectedIndexChanged({
        if (-not $script:syncingRegions) { Load-RegionFields $script:listRegions.SelectedIndex }
    })
    $grpRegions.Controls.Add($script:listRegions)

    $btnAddRegion = New-Object System.Windows.Forms.Button
    $btnAddRegion.Text = '添加区域'
    $btnAddRegion.Location = New-Object System.Drawing.Point((S 442), (S 22))
    $btnAddRegion.Size = New-Object System.Drawing.Size((S 92), (S 26))
    $btnAddRegion.Add_Click({
        $n = @($script:editRegions).Count + 1
        $script:editRegions = @($script:editRegions) + @([pscustomobject]@{
            name = "区域$n"; x1 = 0; y1 = 0; x2 = 200; y2 = 200; hotkey = ''
        })
        Refresh-RegionList -SelectIndex ($script:editRegions.Count - 1)
    })
    $grpRegions.Controls.Add($btnAddRegion)

    $script:btnDelRegion = New-Object System.Windows.Forms.Button
    $script:btnDelRegion.Text = '删除选中'
    $script:btnDelRegion.Location = New-Object System.Drawing.Point((S 442), (S 53))
    $script:btnDelRegion.Size = New-Object System.Drawing.Size((S 92), (S 26))
    $script:btnDelRegion.Add_Click({
        $idx = $script:listRegions.SelectedIndex
        if ($idx -ge 0) {
            $list = New-Object System.Collections.ArrayList
            foreach ($r in @($script:editRegions)) { [void]$list.Add($r) }
            $list.RemoveAt($idx)
            $script:editRegions = @($list.ToArray())
            $nextIdx = if ($idx -ge $script:editRegions.Count) { $script:editRegions.Count - 1 } else { $idx }
            Refresh-RegionList -SelectIndex $nextIdx
        }
    })
    $grpRegions.Controls.Add($script:btnDelRegion)

    $script:btnPickRegion = New-Object System.Windows.Forms.Button
    $script:btnPickRegion.Text = '框选区域'
    $script:btnPickRegion.Location = New-Object System.Drawing.Point((S 442), (S 84))
    $script:btnPickRegion.Size = New-Object System.Drawing.Size((S 92), (S 26))
    $script:btnPickRegion.Add_Click({
        if ($script:listRegions.SelectedIndex -lt 0) { return }
        $hudWasVisible = ($script:HudForm -and -not $script:HudForm.IsDisposed -and $script:HudForm.Visible)
        $script:SettingsForm.Hide()
        if ($hudWasVisible) { $script:HudForm.Hide() }
        [System.Windows.Forms.Application]::DoEvents()
        [System.Threading.Thread]::Sleep(150)
        $rx1 = 0; $ry1 = 0; $rx2 = 0; $ry2 = 0
        $picked = $false
        try {
            $picked = [ScreenshotTool.RegionSelectorForm]::SelectRegion([ref]$rx1, [ref]$ry1, [ref]$rx2, [ref]$ry2)
        } catch {
            Write-Log "框选区域异常: $($_.Exception.ToString())"
            [void][System.Windows.Forms.MessageBox]::Show("框选失败: $($_.Exception.Message)", '截图工具', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        } finally {
            if ($hudWasVisible -and $script:HudForm -and -not $script:HudForm.IsDisposed) { $script:HudForm.Show() }
            $script:SettingsForm.Show()
            $script:SettingsForm.Activate()
        }
        if ($picked) {
            $script:syncingRegions = $true
            try {
                Set-NumValue $script:numX1 $rx1
                Set-NumValue $script:numY1 $ry1
                Set-NumValue $script:numX2 $rx2
                Set-NumValue $script:numY2 $ry2
            } finally {
                $script:syncingRegions = $false
            }
            Sync-RegionFields $script:listRegions.SelectedIndex
        }
    })
    $grpRegions.Controls.Add($script:btnPickRegion)

    $grpRegions.Controls.Add((New-FormLabel '区域名称:' 14 120 68 24))
    $script:txtRegionName = New-Object System.Windows.Forms.TextBox
    $script:txtRegionName.Location = New-Object System.Drawing.Point((S 86), (S 119))
    $script:txtRegionName.Size = New-Object System.Drawing.Size((S 160), (S 24))
    $grpRegions.Controls.Add($script:txtRegionName)

    $grpRegions.Controls.Add((New-FormLabel '区域热键:' 262 120 68 24))
    $script:boxRegionHotkey = New-HotkeyBox ''
    $script:boxRegionHotkey.Location = New-Object System.Drawing.Point((S 334), (S 119))
    $script:boxRegionHotkey.Size = New-Object System.Drawing.Size((S 200), (S 24))
    $grpRegions.Controls.Add($script:boxRegionHotkey)

    $grpRegions.Controls.Add((New-FormLabel '左上角:' 14 154 54 24))
    $script:numX1 = New-Object System.Windows.Forms.NumericUpDown
    $script:numY1 = New-Object System.Windows.Forms.NumericUpDown
    $script:numX1.Location = New-Object System.Drawing.Point((S 72), (S 153))
    $script:numX1.Size = New-Object System.Drawing.Size((S 78), (S 24))
    $script:numX1.Minimum = -20000; $script:numX1.Maximum = 20000
    $script:numY1.Location = New-Object System.Drawing.Point((S 156), (S 153))
    $script:numY1.Size = New-Object System.Drawing.Size((S 78), (S 24))
    $script:numY1.Minimum = -20000; $script:numY1.Maximum = 20000
    $grpRegions.Controls.Add($script:numX1)
    $grpRegions.Controls.Add($script:numY1)

    $grpRegions.Controls.Add((New-FormLabel '右下角:' 254 154 54 24))
    $script:numX2 = New-Object System.Windows.Forms.NumericUpDown
    $script:numY2 = New-Object System.Windows.Forms.NumericUpDown
    $script:numX2.Location = New-Object System.Drawing.Point((S 312), (S 153))
    $script:numX2.Size = New-Object System.Drawing.Size((S 78), (S 24))
    $script:numX2.Minimum = -20000; $script:numX2.Maximum = 20000
    $script:numY2.Location = New-Object System.Drawing.Point((S 396), (S 153))
    $script:numY2.Size = New-Object System.Drawing.Size((S 78), (S 24))
    $script:numY2.Minimum = -20000; $script:numY2.Maximum = 20000
    $grpRegions.Controls.Add($script:numX2)
    $grpRegions.Controls.Add($script:numY2)

    $script:lblRegionSize = New-FormLabel '' 14 184 520 20 $true
    $grpRegions.Controls.Add($script:lblRegionSize)

    $script:txtRegionName.Add_TextChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })
    $script:numX1.Add_ValueChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })
    $script:numY1.Add_ValueChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })
    $script:numX2.Add_ValueChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })
    $script:numY2.Add_ValueChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })
    $script:boxRegionHotkey.Add_TextChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })

    # ============================================================
    # Tab 2：多图贴 Excel
    # ============================================================
    $grpBatchExcel = New-Object System.Windows.Forms.GroupBox
    $grpBatchExcel.Text = 'Excel 字体、行高与历史记录'
    $grpBatchExcel.Location = New-Object System.Drawing.Point((S 10), (S 10))
    $grpBatchExcel.Size = New-Object System.Drawing.Size((S 548), (S 192))
    $tabBatch.Controls.Add($grpBatchExcel)

    $excelFontPresets = [ordered]@{
        '游ゴシック'       = 18.75
        'ＭＳ Ｐゴシック'  = 13.5
        'ＭＳ ゴシック'    = 13.5
        'メイリオ'         = 20.25
        'Meiryo UI'        = 18.75
        'BIZ UDPゴシック'  = 16.5
        '游明朝'           = 18.75
        'ＭＳ Ｐ明朝'      = 13.5
        'ＭＳ 明朝'        = 13.5
    }

    $grpBatchExcel.Controls.Add((New-FormLabel 'Excel 字体名:' 14 24 110 24))
    $script:comboExcelFont = New-Object System.Windows.Forms.ComboBox
    $script:comboExcelFont.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDown
    $script:comboExcelFont.Location = New-Object System.Drawing.Point((S 130), (S 23))
    $script:comboExcelFont.Size = New-Object System.Drawing.Size((S 180), (S 24))
    foreach ($fn in $excelFontPresets.Keys) { [void]$script:comboExcelFont.Items.Add($fn) }
    $script:comboExcelFont.Text = [string]$script:Config.batch.fontFamily
    $script:excelFontPresetsRef = $excelFontPresets
    $script:comboExcelFont.Add_SelectionChangeCommitted({
        $sel = [string]$script:comboExcelFont.SelectedItem
        if ($sel -and $script:excelFontPresetsRef.Contains($sel)) {
            Set-NumValue $script:numRowHeight ([decimal]$script:excelFontPresetsRef[$sel])
        }
    })
    $grpBatchExcel.Controls.Add($script:comboExcelFont)

    $grpBatchExcel.Controls.Add((New-FormLabel '字号 (pt):' 326 24 72 24))
    $script:numFontSize = New-Object System.Windows.Forms.NumericUpDown
    $script:numFontSize.Location = New-Object System.Drawing.Point((S 402), (S 23))
    $script:numFontSize.Size = New-Object System.Drawing.Size((S 66), (S 24))
    $script:numFontSize.DecimalPlaces = 1
    $script:numFontSize.Increment = [decimal]0.5
    $script:numFontSize.Minimum = 6
    $script:numFontSize.Maximum = 72
    Set-NumValue $script:numFontSize ([decimal]$script:Config.batch.fontSizePt)
    $grpBatchExcel.Controls.Add($script:numFontSize)
    $grpBatchExcel.Controls.Add((New-FormLabel 'pt' 474 24 30 24 $true))

    $grpBatchExcel.Controls.Add((New-FormLabel 'Excel 行高 (pt):' 14 58 110 24))
    $script:numRowHeight = New-Object System.Windows.Forms.NumericUpDown
    $script:numRowHeight.Location = New-Object System.Drawing.Point((S 130), (S 57))
    $script:numRowHeight.Size = New-Object System.Drawing.Size((S 90), (S 24))
    $script:numRowHeight.DecimalPlaces = 2
    $script:numRowHeight.Increment = [decimal]0.25
    $script:numRowHeight.Minimum = 5
    $script:numRowHeight.Maximum = 200
    Set-NumValue $script:numRowHeight ([decimal]$script:Config.batch.excelRowHeightPt)
    $grpBatchExcel.Controls.Add($script:numRowHeight)
    $grpBatchExcel.Controls.Add((New-FormLabel '切换预设字体自动填入 11pt 默认行高，可手动微调' 232 58 302 24 $true))

    $grpBatchExcel.Controls.Add((New-FormLabel '图片间隔空行数:' 14 92 110 24))
    $script:numGapRows = New-Object System.Windows.Forms.NumericUpDown
    $script:numGapRows.Location = New-Object System.Drawing.Point((S 130), (S 91))
    $script:numGapRows.Size = New-Object System.Drawing.Size((S 90), (S 24))
    $script:numGapRows.Minimum = 0
    $script:numGapRows.Maximum = 20
    Set-NumValue $script:numGapRows ([int]$script:Config.batch.gapRows)
    $grpBatchExcel.Controls.Add($script:numGapRows)
    $grpBatchExcel.Controls.Add((New-FormLabel '相邻两张图片之间额外插入的空行数' 232 92 302 24 $true))

    $grpBatchExcel.Controls.Add((New-FormLabel '历史最大条数:' 14 126 110 24))
    $script:numMaxHistory = New-Object System.Windows.Forms.NumericUpDown
    $script:numMaxHistory.Location = New-Object System.Drawing.Point((S 130), (S 125))
    $script:numMaxHistory.Size = New-Object System.Drawing.Size((S 90), (S 24))
    $script:numMaxHistory.Minimum = 0
    $script:numMaxHistory.Maximum = 9999
    Set-NumValue $script:numMaxHistory ([int]$script:Config.batch.maxHistory)
    $grpBatchExcel.Controls.Add($script:numMaxHistory)
    $grpBatchExcel.Controls.Add((New-FormLabel '0 = 永不自动删除（存于 temp）' 232 126 224 24 $true))

    $btnOpenTemp = New-Object System.Windows.Forms.Button
    $btnOpenTemp.Text = '打开目录'
    $btnOpenTemp.Location = New-Object System.Drawing.Point((S 464), (S 124))
    $btnOpenTemp.Size = New-Object System.Drawing.Size((S 70), (S 26))
    $btnOpenTemp.Add_Click({
        if (-not (Test-Path -LiteralPath $script:BatchRoot -PathType Container)) {
            New-Item -ItemType Directory -Path $script:BatchRoot -Force | Out-Null
        }
        Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$($script:BatchRoot)`""
    })
    $grpBatchExcel.Controls.Add($btnOpenTemp)

    $grpBatchExcel.Controls.Add((New-FormLabel '图片按原始像素比例写入 CF_HTML 复合表格，可在托盘「历史记录」重复制。' 14 160 520 20 $true))

    $grpBatchHotkeys = New-Object System.Windows.Forms.GroupBox
    $grpBatchHotkeys.Text = '多图记录热键'
    $grpBatchHotkeys.Location = New-Object System.Drawing.Point((S 10), (S 212))
    $grpBatchHotkeys.Size = New-Object System.Drawing.Size((S 548), (S 98))
    $tabBatch.Controls.Add($grpBatchHotkeys)

    $grpBatchHotkeys.Controls.Add((New-FormLabel '开始记录热键:' 14 26 110 24))
    $script:HotkeyBoxes.batchStart = New-HotkeyBox ($script:Config.batch.startHotkey)
    $script:HotkeyBoxes.batchStart.Location = New-Object System.Drawing.Point((S 130), (S 25))
    $script:HotkeyBoxes.batchStart.Size = New-Object System.Drawing.Size((S 200), (S 24))
    $grpBatchHotkeys.Controls.Add($script:HotkeyBoxes.batchStart)

    $grpBatchHotkeys.Controls.Add((New-FormLabel '结束记录热键:' 14 60 110 24))
    $script:HotkeyBoxes.batchEnd = New-HotkeyBox ($script:Config.batch.endHotkey)
    $script:HotkeyBoxes.batchEnd.Location = New-Object System.Drawing.Point((S 130), (S 59))
    $script:HotkeyBoxes.batchEnd.Size = New-Object System.Drawing.Size((S 200), (S 24))
    $grpBatchHotkeys.Controls.Add($script:HotkeyBoxes.batchEnd)

    $grpBatchHotkeys.Controls.Add((New-FormLabel ("支持单键、组合键或鼠标侧键；`r`n按退格键 / Delete 清空禁用。") 342 24 192 60 $true))

    $grpBatchTips = New-Object System.Windows.Forms.GroupBox
    $grpBatchTips.Text = '使用流程说明'
    $grpBatchTips.Location = New-Object System.Drawing.Point((S 10), (S 320))
    $grpBatchTips.Size = New-Object System.Drawing.Size((S 548), (S 134))
    $tabBatch.Controls.Add($grpBatchTips)

    $batchGuide = "1. 按「开始记录」热键（或托盘菜单），在脚本目录\temp\时间戳\ 下创建本次批次。`r`n" +
                  "2. 使用全屏 / 窗口 / 固定区域热键连续截多张图（记录期间不覆写剪贴板）。`r`n" +
                  "3. 按「结束记录」热键，自动计算每张图跨行数并写入 CF_HTML 剪贴板。`r`n" +
                  "4. 切到 Excel 按一次 Ctrl+V 即可贴入；旧批次可在托盘「历史记录」中随时重复制。"
    $grpBatchTips.Controls.Add((New-FormLabel $batchGuide 14 24 520 102 $true))

    # ============================================================
    # Tab 3：按键序列
    # ============================================================
    $grpSeqFile = New-Object System.Windows.Forms.GroupBox
    $grpSeqFile.Text = 'TSV 序列文件'
    $grpSeqFile.Location = New-Object System.Drawing.Point((S 10), (S 10))
    $grpSeqFile.Size = New-Object System.Drawing.Size((S 548), (S 86))
    $tabSeq.Controls.Add($grpSeqFile)

    $grpSeqFile.Controls.Add((New-FormLabel 'TSV 路径:' 14 24 80 24))
    $script:txtTsvPath = New-Object System.Windows.Forms.TextBox
    $script:txtTsvPath.Location = New-Object System.Drawing.Point((S 100), (S 23))
    $script:txtTsvPath.Size = New-Object System.Drawing.Size((S 286), (S 24))
    $script:txtTsvPath.Text = $script:Config.sequence.tsvPath
    $grpSeqFile.Controls.Add($script:txtTsvPath)

    $btnBrowseTsv = New-Object System.Windows.Forms.Button
    $btnBrowseTsv.Text = '浏览…'
    $btnBrowseTsv.Location = New-Object System.Drawing.Point((S 394), (S 22))
    $btnBrowseTsv.Size = New-Object System.Drawing.Size((S 66), (S 26))
    $btnBrowseTsv.Add_Click({
        $d = New-Object System.Windows.Forms.OpenFileDialog
        $d.Title = '选择 TSV 按键序列文件'
        $d.Filter = 'TSV 文件 (*.tsv;*.txt)|*.tsv;*.txt|所有文件 (*.*)|*.*'
        if ($script:txtTsvPath.Text -and (Test-Path -LiteralPath (Split-Path $script:txtTsvPath.Text -Parent) -PathType Container)) {
            $d.InitialDirectory = Split-Path $script:txtTsvPath.Text -Parent
        }
        try {
            if ($d.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                $script:txtTsvPath.Text = $d.FileName
            }
        } finally { $d.Dispose() }
    })
    $grpSeqFile.Controls.Add($btnBrowseTsv)

    $btnReloadTsv = New-Object System.Windows.Forms.Button
    $btnReloadTsv.Text = '重载'
    $btnReloadTsv.Location = New-Object System.Drawing.Point((S 468), (S 22))
    $btnReloadTsv.Size = New-Object System.Drawing.Size((S 66), (S 26))
    $btnReloadTsv.Add_Click({
        $p = $script:txtTsvPath.Text.Trim()
        if (Load-SequenceTsv -Path $p -Silent $true) {
            $script:lblTsvStatus.Text = "已加载：共 $($script:seqGroups.Count) 组"
        } else {
            $script:lblTsvStatus.Text = '未加载到有效 TSV 文件，请检查路径'
        }
    })
    $grpSeqFile.Controls.Add($btnReloadTsv)

    $tsvInfo = if (@($script:seqGroups).Count -gt 0) { "当前已加载：共 $(@($script:seqGroups).Count) 组" } else { '当前未加载 TSV 文件' }
    $script:lblTsvStatus = New-FormLabel $tsvInfo 14 56 520 22 $true
    $grpSeqFile.Controls.Add($script:lblTsvStatus)

    $grpSeqHotkeys = New-Object System.Windows.Forms.GroupBox
    $grpSeqHotkeys.Text = '序列控制与自动执行热键（支持单键、组合键及鼠标侧键）'
    $grpSeqHotkeys.Location = New-Object System.Drawing.Point((S 10), (S 106))
    $grpSeqHotkeys.Size = New-Object System.Drawing.Size((S 548), (S 166))
    $tabSeq.Controls.Add($grpSeqHotkeys)

    $grpSeqHotkeys.Controls.Add((New-FormLabel '上一组:' 14 26 80 24))
    $script:HotkeyBoxes.prevGroup = New-HotkeyBox ($script:Config.sequence.hotkeys.prevGroup)
    $script:HotkeyBoxes.prevGroup.Location = New-Object System.Drawing.Point((S 98), (S 25))
    $script:HotkeyBoxes.prevGroup.Size = New-Object System.Drawing.Size((S 164), (S 24))
    $grpSeqHotkeys.Controls.Add($script:HotkeyBoxes.prevGroup)

    $grpSeqHotkeys.Controls.Add((New-FormLabel '下一组:' 282 26 80 24))
    $script:HotkeyBoxes.nextGroup = New-HotkeyBox ($script:Config.sequence.hotkeys.nextGroup)
    $script:HotkeyBoxes.nextGroup.Location = New-Object System.Drawing.Point((S 366), (S 25))
    $script:HotkeyBoxes.nextGroup.Size = New-Object System.Drawing.Size((S 168), (S 24))
    $grpSeqHotkeys.Controls.Add($script:HotkeyBoxes.nextGroup)

    $grpSeqHotkeys.Controls.Add((New-FormLabel '上一个:' 14 60 80 24))
    $script:HotkeyBoxes.prevStep = New-HotkeyBox ($script:Config.sequence.hotkeys.prevStep)
    $script:HotkeyBoxes.prevStep.Location = New-Object System.Drawing.Point((S 98), (S 59))
    $script:HotkeyBoxes.prevStep.Size = New-Object System.Drawing.Size((S 164), (S 24))
    $grpSeqHotkeys.Controls.Add($script:HotkeyBoxes.prevStep)

    $grpSeqHotkeys.Controls.Add((New-FormLabel '下一个:' 282 60 80 24))
    $script:HotkeyBoxes.nextStep = New-HotkeyBox ($script:Config.sequence.hotkeys.nextStep)
    $script:HotkeyBoxes.nextStep.Location = New-Object System.Drawing.Point((S 366), (S 59))
    $script:HotkeyBoxes.nextStep.Size = New-Object System.Drawing.Size((S 168), (S 24))
    $grpSeqHotkeys.Controls.Add($script:HotkeyBoxes.nextStep)

    $grpSeqHotkeys.Controls.Add((New-FormLabel '自动执行:' 14 94 80 24))
    $script:HotkeyBoxes.autoToggle = New-HotkeyBox ($script:Config.sequence.hotkeys.autoToggle)
    $script:HotkeyBoxes.autoToggle.Location = New-Object System.Drawing.Point((S 98), (S 93))
    $script:HotkeyBoxes.autoToggle.Size = New-Object System.Drawing.Size((S 164), (S 24))
    $grpSeqHotkeys.Controls.Add($script:HotkeyBoxes.autoToggle)

    $grpSeqHotkeys.Controls.Add((New-FormLabel '执行间隔:' 282 94 80 24))
    $script:numAutoInterval = New-Object System.Windows.Forms.NumericUpDown
    $script:numAutoInterval.Location = New-Object System.Drawing.Point((S 366), (S 93))
    $script:numAutoInterval.Size = New-Object System.Drawing.Size((S 90), (S 24))
    $script:numAutoInterval.Minimum = 50
    $script:numAutoInterval.Maximum = 60000
    $script:numAutoInterval.Increment = 50
    Set-NumValue $script:numAutoInterval ([int]$script:Config.sequence.autoIntervalMs)
    $grpSeqHotkeys.Controls.Add($script:numAutoInterval)
    $grpSeqHotkeys.Controls.Add((New-FormLabel '毫秒(ms)' 462 94 72 24 $true))

    $grpSeqHotkeys.Controls.Add((New-FormLabel '「上一个」仅回退指针不执行；自动执行仅跑当前组，运行中按启停键或 Esc 急停。' 14 130 520 24 $true))

    $grpHud = New-Object System.Windows.Forms.GroupBox
    $grpHud.Text = '状态悬浮条（HUD）'
    $grpHud.Location = New-Object System.Drawing.Point((S 10), (S 282))
    $grpHud.Size = New-Object System.Drawing.Size((S 548), (S 66))
    $tabSeq.Controls.Add($grpHud)

    $script:chkShowHud = New-Object System.Windows.Forms.CheckBox
    $script:chkShowHud.Text = '显示状态悬浮条（置顶、不抢焦点、鼠标穿透）'
    $script:chkShowHud.Location = New-Object System.Drawing.Point((S 14), (S 28))
    $script:chkShowHud.Size = New-Object System.Drawing.Size((S 264), (S 24))
    $script:chkShowHud.Checked = [bool]$script:Config.sequence.showHud
    $grpHud.Controls.Add($script:chkShowHud)

    $grpHud.Controls.Add((New-FormLabel '显示位置:' 282 28 76 24))
    $script:comboHudPos = New-Object System.Windows.Forms.ComboBox
    $script:comboHudPos.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:comboHudPos.Location = New-Object System.Drawing.Point((S 366), (S 27))
    $script:comboHudPos.Size = New-Object System.Drawing.Size((S 168), (S 24))
    $hudPosMap = @(
        @{ key = 'BottomRight'; label = '右下角' }
        @{ key = 'TopRight';    label = '右上角' }
        @{ key = 'TopLeft';     label = '左上角' }
        @{ key = 'BottomLeft';  label = '左下角' }
    )
    $selHudIdx = 0
    for ($i = 0; $i -lt $hudPosMap.Count; $i++) {
        [void]$script:comboHudPos.Items.Add($hudPosMap[$i].label)
        if ($hudPosMap[$i].key -ieq $script:Config.sequence.hudPosition) { $selHudIdx = $i }
    }
    $script:comboHudPos.SelectedIndex = $selHudIdx
    $grpHud.Controls.Add($script:comboHudPos)

    $grpTsvSyntax = New-Object System.Windows.Forms.GroupBox
    $grpTsvSyntax.Text = 'TSV 指令格式说明（每行一组，第 1 列为组名，Tab 分隔）'
    $grpTsvSyntax.Location = New-Object System.Drawing.Point((S 10), (S 358))
    $grpTsvSyntax.Size = New-Object System.Drawing.Size((S 548), (S 162))
    $tabSeq.Controls.Add($grpTsvSyntax)

    $tsvHelp = "• 粘贴文本： 直接写文本即可；以冒号开头时用双冒号转义（::abc → :abc）`r`n" +
               "• 文本转义： \n（换行） / \t（Tab） / \\（反斜杠）；其他 \x 原样保留`r`n" +
               "• 模拟按键： :UP / :DOWN / :LEFT / :RIGHT / :TAB / :ENTER / :SPACE`r`n" +
               "• 截图操作： :FULL（全屏） / :WIN（当前窗口） / :REGION:区域名`r`n" +
               "• 批量与粘贴： :REC_START / :REC_END / :PASTE（发送 Ctrl+V）`r`n" +
               "示例行： 测试组1[Tab]admin[Tab]:TAB[Tab]123456[Tab]:ENTER[Tab]:REC_START[Tab]:WIN[Tab]:REC_END"
    $grpTsvSyntax.Controls.Add((New-FormLabel $tsvHelp 14 22 520 132 $true))

    # 初始化 Tab 1 状态
    Refresh-RegionList -SelectIndex 0
    Update-FilenamePreview
    Update-SaveFileFields

    # ============================================================
    # 底部按钮（右对齐）
    # ============================================================
    $script:btnSave = New-Object System.Windows.Forms.Button
    $script:btnSave.Text = '保存'
    $script:btnSave.Location = New-Object System.Drawing.Point((S 406), (S 592))
    $script:btnSave.Size = New-Object System.Drawing.Size((S 92), (S 30))
    $form.Controls.Add($script:btnSave)

    $script:btnCancel = New-Object System.Windows.Forms.Button
    $script:btnCancel.Text = '取消'
    $script:btnCancel.Location = New-Object System.Drawing.Point((S 506), (S 592))
    $script:btnCancel.Size = New-Object System.Drawing.Size((S 92), (S 30))
    $script:btnCancel.Add_Click({ $script:SettingsForm.Close() })
    $form.Controls.Add($script:btnCancel)

    # --- 保存逻辑 ---
    $script:btnSave.Add_Click({
        if ($script:listRegions.SelectedIndex -ge 0) { Sync-RegionFields $script:listRegions.SelectedIndex }

        $saveToFile = $script:chkSaveFile.Checked
        $dir = $script:txtDir.Text.Trim()
        $prefix = $script:txtPrefix.Text.Trim()
        if ($saveToFile) {
            if (-not $dir) { [void][System.Windows.Forms.MessageBox]::Show('请填写保存目录。', '截图工具'); return }
            if (-not (Test-Path -LiteralPath $dir -PathType Container)) {
                try { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
                catch {
                    [void][System.Windows.Forms.MessageBox]::Show("目录不存在且创建失败: $dir`n$($_.Exception.Message)", '截图工具', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error); return
                }
            }
            $probe = Join-Path $dir ('.writetest_' + [guid]::NewGuid().ToString('N'))
            try {
                [System.IO.File]::WriteAllText($probe, 'test')
                Remove-Item -LiteralPath $probe -Force
            } catch {
                [void][System.Windows.Forms.MessageBox]::Show("目录不可写: $dir`n$($_.Exception.Message)", '截图工具', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error); return
            }
            if (-not $prefix) { [void][System.Windows.Forms.MessageBox]::Show('文件名前缀不能为空。', '截图工具'); return }
            if ($prefix -match '[\\/:*?"<>|]') { [void][System.Windows.Forms.MessageBox]::Show('前缀包含非法文件名字符。', '截图工具'); return }
        }

        $format = if ($saveToFile) { $script:comboFormat.SelectedItem.ToString().ToLower() } else { $script:Config.format }
        $jpgQuality = if ($saveToFile) { [int]$script:trackQuality.Value } else { $script:Config.jpgQuality }
        $pad = if ($saveToFile) { [int]$script:numPad.Value } else { $script:Config.padWidth }

        $regions = @($script:editRegions | ForEach-Object { Copy-Region $_ })
        if ($regions.Count -eq 0) { [void][System.Windows.Forms.MessageBox]::Show('请至少添加一个区域。', '截图工具'); return }
        foreach ($reg in $regions) {
            if (([int]$reg.x2 -le [int]$reg.x1) -or ([int]$reg.y2 -le [int]$reg.y1)) {
                [void][System.Windows.Forms.MessageBox]::Show("区域 '$($reg.name)' 坐标无效：右下角必须大于左上角。", '截图工具'); return
            }
        }

        # 收集所有热键并做全局去重
        $newStatic = @(
            @{ id = 1;  name = 'fullScreen'; label = '全屏热键'; str = Get-HotkeyBoxString $script:HotkeyBoxes.fullScreen }
            @{ id = 2;  name = 'window';     label = '窗口热键'; str = Get-HotkeyBoxString $script:HotkeyBoxes.window }
            @{ id = 10; name = 'batchStart'; label = '开始记录'; str = Get-HotkeyBoxString $script:HotkeyBoxes.batchStart }
            @{ id = 11; name = 'batchEnd';   label = '结束记录'; str = Get-HotkeyBoxString $script:HotkeyBoxes.batchEnd }
            @{ id = 20; name = 'prevGroup';  label = '上一组';   str = Get-HotkeyBoxString $script:HotkeyBoxes.prevGroup }
            @{ id = 21; name = 'nextGroup';  label = '下一组';   str = Get-HotkeyBoxString $script:HotkeyBoxes.nextGroup }
            @{ id = 22; name = 'prevStep';   label = '上一个';   str = Get-HotkeyBoxString $script:HotkeyBoxes.prevStep }
            @{ id = 23; name = 'nextStep';   label = '下一个';   str = Get-HotkeyBoxString $script:HotkeyBoxes.nextStep }
            @{ id = 24; name = 'autoToggle'; label = '自动执行'; str = Get-HotkeyBoxString $script:HotkeyBoxes.autoToggle }
        )
        $seen = @{}
        foreach ($item in $newStatic) {
            if ($item.str) {
                if ($seen.ContainsKey($item.str)) {
                    [void][System.Windows.Forms.MessageBox]::Show("热键重复: $($item.str)（$($item.label) 与 $($seen[$item.str])）", '截图工具'); return
                }
                $seen[$item.str] = $item.label
            }
        }
        $regionHkList = @()
        foreach ($reg in $regions) {
            $s = $reg.hotkey
            if ($s) {
                if ($seen.ContainsKey($s)) {
                    [void][System.Windows.Forms.MessageBox]::Show("热键重复: $s（区域 $($reg.name) 与 $($seen[$s])）", '截图工具'); return
                }
                $seen[$s] = "区域 $($reg.name)"
            }
            $regionHkList += $s
        }

        # 应用热键（失败则回滚到旧配置）
        $oldStatic = Get-AllStaticHotkeyEntries $script:Config
        $oldRegionHotkeys = @($script:Config.regions | ForEach-Object { $_.hotkey })
        try {
            # 先注销全部旧热键，避免新旧热键互换时临时撞车
            foreach ($o in $oldStatic) { $script:HotkeyForm.UnapplyHotkey($o.id) }
            for ($i = 0; $i -lt $oldRegionHotkeys.Count; $i++) { $script:HotkeyForm.UnapplyHotkey(100 + $i) }

            foreach ($item in $newStatic) {
                if ($item.str) {
                    $p = ConvertFrom-HotkeyString $item.str
                    if (-not $p) { throw "热键格式无效: $($item.str)" }
                    if (-not $script:HotkeyForm.ApplyHotkey($item.id, $p.Mods, $p.Vk)) {
                        throw "热键不可用（可能被其他程序占用）: $($item.str)（$($item.label)）"
                    }
                }
            }
            for ($i = 0; $i -lt $regions.Count; $i++) {
                $s = $regionHkList[$i]
                if ($s) {
                    $p = ConvertFrom-HotkeyString $s
                    if (-not $p) { throw "热键格式无效: $s" }
                    if (-not $script:HotkeyForm.ApplyHotkey(100 + $i, $p.Mods, $p.Vk)) {
                        throw "热键不可用（可能被其他程序占用）: $s（区域 $($regions[$i].name)）"
                    }
                }
            }
        } catch {
            foreach ($item in $newStatic) { $script:HotkeyForm.UnapplyHotkey($item.id) }
            $maxBoth = [Math]::Max($oldRegionHotkeys.Count, $regions.Count)
            for ($i = 0; $i -lt $maxBoth; $i++) { $script:HotkeyForm.UnapplyHotkey(100 + $i) }
            foreach ($o in $oldStatic) {
                if ($o.str) { $p = ConvertFrom-HotkeyString $o.str; if ($p) { [void]$script:HotkeyForm.ApplyHotkey($o.id, $p.Mods, $p.Vk) } }
            }
            for ($i = 0; $i -lt $oldRegionHotkeys.Count; $i++) {
                $old = $oldRegionHotkeys[$i]
                if ($old) { $p = ConvertFrom-HotkeyString $old; if ($p) { [void]$script:HotkeyForm.ApplyHotkey(100 + $i, $p.Mods, $p.Vk) } }
            }
            [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, '截图工具', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            return
        }

        # 提交配置
        $script:Config.saveToFile = $saveToFile
        $script:Config.showBalloon = $script:chkBalloon.Checked
        if ($saveToFile) {
            $script:Config.saveDir = $dir
            $script:Config.prefix = $prefix
        }
        $script:Config.format = $format
        $script:Config.jpgQuality = $jpgQuality
        $script:Config.padWidth = $pad
        $script:Config.hotkeys.fullScreen = $newStatic[0].str
        $script:Config.hotkeys.window     = $newStatic[1].str
        $script:Config.batch.excelRowHeightPt = [double]$script:numRowHeight.Value
        $script:Config.batch.gapRows          = [int]$script:numGapRows.Value
        $script:Config.batch.maxHistory       = [int]$script:numMaxHistory.Value
        $script:Config.batch.fontFamily       = $script:comboExcelFont.Text.Trim()
        $script:Config.batch.fontSizePt       = [double]$script:numFontSize.Value
        $script:Config.batch.startHotkey      = $newStatic[2].str
        $script:Config.batch.endHotkey        = $newStatic[3].str

        $oldTsv = $script:Config.sequence.tsvPath
        $newTsv = $script:txtTsvPath.Text.Trim()
        $script:Config.sequence.tsvPath        = $newTsv
        $script:Config.sequence.autoIntervalMs = [int]$script:numAutoInterval.Value
        $script:Config.sequence.showHud        = $script:chkShowHud.Checked
        $hudKeys = @('BottomRight', 'TopRight', 'TopLeft', 'BottomLeft')
        $script:Config.sequence.hudPosition    = $hudKeys[[Math]::Max(0, $script:comboHudPos.SelectedIndex)]
        $script:Config.sequence.hotkeys.prevGroup  = $newStatic[4].str
        $script:Config.sequence.hotkeys.nextGroup  = $newStatic[5].str
        $script:Config.sequence.hotkeys.prevStep   = $newStatic[6].str
        $script:Config.sequence.hotkeys.nextStep   = $newStatic[7].str
        $script:Config.sequence.hotkeys.autoToggle = $newStatic[8].str

        for ($i = 0; $i -lt $regions.Count; $i++) { $regions[$i].hotkey = $regionHkList[$i] }
        $script:Config.regions = $regions

        try { Save-Config }
        catch {
            Write-Log "保存配置失败: $($_.Exception.ToString())"
            [void][System.Windows.Forms.MessageBox]::Show("保存配置文件失败: $($_.Exception.Message)", '截图工具', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            return
        }
        if ($newTsv -ne $oldTsv) {
            Load-SequenceTsv -Path $newTsv -Silent $true | Out-Null
        }
        Prune-BatchHistory
        $script:SettingsForm.Close()
        Build-TrayMenu
        Update-Hud
        Show-Balloon '设置已保存'
    })

    try {
        [void]$form.ShowDialog()
    } finally {
        if ($script:HotkeyForm -and -not $script:HotkeyForm.IsDisposed) {
            $script:HotkeyForm.SuspendMouseHook = $false
        }
        $script:SettingsForm.Dispose()
        $script:SettingsForm = $null
    }
}

# ============================================================
# 内置自检
# ============================================================
function Invoke-SelfTest {
    $script:pass = 0; $script:fail = 0
    function Assert-True {
        param([bool]$Cond, [string]$Name)
        if ($Cond) { $script:pass++ } else { $script:fail++; Write-Host "FAIL: $Name" }
    }

    # 1) 配置合并与深拷贝
    $def = Get-DefaultConfig
    $custom = [pscustomobject]@{
        jpgQuality = 150
        hotkeys    = [pscustomobject]@{ fullScreen = ''; window = 'Ctrl+Alt+W' }
        batch      = [pscustomobject]@{ excelRowHeightPt = 15.0; gapRows = 2; startHotkey = 'F9'; endHotkey = 'F10' }
        sequence   = [pscustomobject]@{ autoIntervalMs = 300; hudPosition = 'TopRight' }
    }
    $merged = Merge-Config $def $custom
    Assert-True ($merged.hotkeys.fullScreen -eq '') "空 fullScreen 热键不被默认值覆盖"
    Assert-True ($merged.jpgQuality -eq 100) "jpgQuality 超上限裁剪到 100"
    Assert-True ($merged.batch.excelRowHeightPt -eq 15.0 -and $merged.batch.gapRows -eq 2) "batch 配置合并正确"
    Assert-True ($merged.sequence.autoIntervalMs -eq 300 -and $merged.sequence.hudPosition -eq 'TopRight') "sequence 配置合并正确"

    $origReg = [pscustomobject]@{ name = '原区域'; x1 = 10; y1 = 20; x2 = 100; y2 = 200; hotkey = 'Ctrl+1' }
    $cloneReg = Copy-Region $origReg
    $cloneReg.name = '已修改'
    Assert-True ($origReg.name -eq '原区域') "Copy-Region 深拷贝隔离原对象"

    # 2) 热键解析/格式化（含单键与鼠标侧键）
    $p = ConvertFrom-HotkeyString 'Ctrl+Shift+F1'
    Assert-True ($null -ne $p -and $p.Mods -eq 6 -and $p.Vk -eq 0x70) "解析 Ctrl+Shift+F1"
    Assert-True ((ConvertTo-HotkeyString 6 0x70) -eq 'Ctrl+Shift+F1') "格式化 Ctrl+Shift+F1"
    $pSingle = ConvertFrom-HotkeyString 'F8'
    Assert-True ($null -ne $pSingle -and $pSingle.Mods -eq 0 -and $pSingle.Vk -eq 0x77) "解析单键 F8"
    $pMouse1 = ConvertFrom-HotkeyString 'XButton1'
    Assert-True ($null -ne $pMouse1 -and $pMouse1.Mods -eq 0 -and $pMouse1.Vk -eq 5) "解析单键鼠标侧键 XButton1"
    $pMouse2 = ConvertFrom-HotkeyString 'Ctrl+XButton2'
    Assert-True ($null -ne $pMouse2 -and $pMouse2.Mods -eq 2 -and $pMouse2.Vk -eq 6) "解析组合鼠标侧键 Ctrl+XButton2"
    Assert-True ((ConvertTo-HotkeyString 2 6) -eq 'Ctrl+XButton2') "格式化 Ctrl+XButton2"
    Assert-True ($null -eq (ConvertFrom-HotkeyString 'Ctrl+Alt')) "缺主键 -> null"

    # 3) CF_HTML 构造与 UTF-8 字节偏移校验
    Assert-True (([ScreenshotTool.BatchService]::CalcRowSpan(300, 15.0)) -eq 15) "行高15pt(20px) 图高300px -> 15行"
    Assert-True (([ScreenshotTool.BatchService]::CalcRowSpan(301, 15.0)) -eq 16) "行高15pt(20px) 图高301px -> 16行"
    $tmp = Join-Path $env:TEMP ('ScreenshotToolTest_中文_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tmp | Out-Null
    $imgA = Join-Path $tmp 'img_0001.png'
    $imgB = Join-Path $tmp 'img_0002.png'
    $cfBytes = [ScreenshotTool.BatchService]::BuildCfHtmlBytes(@($imgA, $imgB), @(400, 500), @(40, 60), 15.0, 2, 'ＭＳ Ｐゴシック', 11.0)
    $cfStr = [System.Text.Encoding]::UTF8.GetString($cfBytes)
    $mStart = [regex]::Match($cfStr, 'StartHTML:(\d+)')
    $mEnd   = [regex]::Match($cfStr, 'EndHTML:(\d+)')
    Assert-True ($mStart.Success -and $mEnd.Success -and ([int]$mEnd.Groups[1].Value -eq $cfBytes.Length)) "CF_HTML EndHTML 精确等于 UTF-8 总字节数"
    Assert-True ($cfStr.Contains('font-family:"ＭＳ Ｐゴシック";font-size:11pt;')) "CF_HTML 正确写入日语字体名与字号"
    $trCount = ([regex]::Matches($cfStr, '<tr ')).Count
    Assert-True ($trCount -eq (2 + 2 + 3)) "CF_HTML 行数正确 (2行 + 2空行 + 3行 = 7行)"

    # 4) TSV 序列解析与转义（新语法：普通文本直接粘贴，: 为指令，:: 转义前导冒号）
    $tsvSample = "登录测试`thttps://example.com:8080`t:TAB`t::leadingColon`t:ENTER`t:REC_START`t:REGION:区域1`t:REC_END`r`n第二组`t:DOWN`t:SPACE`t`t:FULL"
    $parsedGroups = @(Parse-SequenceTsvContent $tsvSample)
    Assert-True ($parsedGroups.Count -eq 2) "TSV 解析出 2 组"
    Assert-True ($parsedGroups[0].name -eq '登录测试' -and $parsedGroups[0].steps.Count -eq 7) "第 1 组组名与 7 个步骤正确"
    Assert-True ($parsedGroups[0].steps[0] -eq 'https://example.com:8080') "普通文本无需冒号前缀"
    Assert-True ($parsedGroups[0].steps[2] -eq '::leadingColon') "双冒号转义文本保留原样待执行剥离"
    Assert-True ($parsedGroups[1].steps.Count -eq 3) "空单元格自动忽略"
    Assert-True ((Unescape-PasteText 'a\nb\tc\\d') -eq "a`r`nb`tc\d") "Unescape-PasteText 正确处理 \n \t \\"
    Assert-True ((Unescape-PasteText 'C:\Users\abc') -eq 'C:\Users\abc') "未知反斜杠转义原样保留"
    Assert-True ($merged.batch.maxHistory -eq 20) "batch.maxHistory 默认 20"

    # 5) 隐藏窗 + 键盘与鼠标侧键热键注册
    $f = New-Object ScreenshotTool.HotkeyForm
    $null = $f.Handle
    $okReg = $f.ApplyHotkey(99, 7, 0x7B)
    Assert-True $okReg "RegisterHotKey(隐藏窗) 成功"
    $okMouse = $f.ApplyHotkey(98, 0, 5)
    Assert-True $okMouse "鼠标侧键 XButton1 钩子注册成功"
    Assert-True (-not $f.Visible) "隐藏窗不可见"
    $f.UnapplyHotkey(98)
    $f.UnapplyHotkey(99)
    $f.Dispose()

    # 6) 截屏与番号命名链路
    Set-Content -LiteralPath (Join-Path $tmp 'shot_0003.png') -Value 'x'
    $fp = $null; $ck = $false
    [ScreenshotTool.CaptureService]::Capture(0, 0, 100, 80, $tmp, 'shot', 'png', 90, 4, $true, [ref]$fp, [ref]$ck)
    Assert-True ((Split-Path $fp -Leaf) -eq 'shot_0004.png') "已有 0003 -> 从 0004 开始"
    Assert-True $ck "剪切板写入成功"

    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue

    Write-Host "自检完成: 通过 $($script:pass) / 失败 $($script:fail)"
    if ($script:fail -gt 0) { return 1 }
    return 0
}

# ============================================================
# 入口
# ============================================================
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

if (-not ('ScreenshotTool.CaptureService' -as [type])) {
    Add-Type -Path (Join-Path $PSScriptRoot 'ScreenshotTool.Core.cs') -ReferencedAssemblies @('System.Windows.Forms.dll', 'System.Drawing.dll') -ErrorAction Stop
} else {
    $hasFontOverload = $false
    if ('ScreenshotTool.BatchService' -as [type]) {
        foreach ($m in [ScreenshotTool.BatchService].GetMethods()) {
            if ($m.Name -eq 'BuildCfHtmlBytes' -and $m.GetParameters().Length -eq 7) { $hasFontOverload = $true; break }
        }
    }
    $hasLatest = $hasFontOverload -and ('ScreenshotTool.InputService' -as [type]) -and ('ScreenshotTool.HudForm' -as [type]) -and ('ScreenshotTool.RegionSelectorForm' -as [type])
    if (-not $hasLatest) {
        [void][System.Windows.Forms.MessageBox]::Show('检测到旧版代码缓存，请关闭并重新打开 PowerShell 窗口后再次运行本工具。', '截图工具')
        exit 1
    }
}
[void][ScreenshotTool.NativeMethods]::SetProcessDPIAware()

if ($Test) {
    $script:Config = Read-Config
    exit (Invoke-SelfTest)
}

# 单实例（会话级，非管理员可用）
$script:Mutex = New-Object System.Threading.Mutex($false, 'Local\ScreenshotToolSingleInstance')
if (-not $script:Mutex.WaitOne(0)) {
    [void][System.Windows.Forms.MessageBox]::Show('截图工具已在运行。', '截图工具')
    exit 1
}

$script:Config = Read-Config

# 仅在开启保存到文件时确保保存目录存在
if ($script:Config.saveToFile -and $script:Config.saveDir -and -not (Test-Path -LiteralPath $script:Config.saveDir -PathType Container)) {
    try { New-Item -ItemType Directory -Path $script:Config.saveDir -Force | Out-Null }
    catch { Write-Log "创建保存目录失败: $($_.Exception.ToString())" }
}

$script:SettingsForm  = $null
$script:HotkeyForm    = $null
$script:HudForm       = $null
$script:notifyIcon    = $null
$script:trayBitmap    = $null
$script:trayHicon     = [IntPtr]::Zero
$script:failedHotkeys = @()

$script:isRecording   = $false
$script:batchItems    = New-Object System.Collections.ArrayList
$script:batchDir      = $null
$script:seqGroups     = @()
$script:seqGroupIndex = 0
$script:seqStepIndex  = 0
$script:autoRunning   = $false
$script:autoTimer     = $null

# 启动时按 maxHistory 清理超出的多图历史记录
Prune-BatchHistory

# 隐藏消息窗 + 注册热键
$script:HotkeyForm = New-Object ScreenshotTool.HotkeyForm
$script:HotkeyForm.Add_HotkeyPressed({
    param($s, $e)
    try { Invoke-HotkeyAction $e.Id }
    catch { Write-Log "热键处理异常: $($_.Exception.ToString())" }
})
$null = $script:HotkeyForm.Handle

foreach ($entry in (Get-AllStaticHotkeyEntries $script:Config)) {
    if ($entry.str) {
        $p = ConvertFrom-HotkeyString $entry.str
        if ($p) {
            if (-not $script:HotkeyForm.ApplyHotkey($entry.id, $p.Mods, $p.Vk)) {
                $script:failedHotkeys += "$($entry.str)（$($entry.label)）"
            }
        } else {
            $script:failedHotkeys += "$($entry.str)（$($entry.label) 格式非法）"
        }
    }
}
$initRegions = @($script:Config.regions)
for ($i = 0; $i -lt $initRegions.Count; $i++) {
    $reg = $initRegions[$i]
    $str = $reg.hotkey
    if ($str) {
        $p = ConvertFrom-HotkeyString $str
        if ($p) {
            if (-not $script:HotkeyForm.ApplyHotkey(100 + $i, $p.Mods, $p.Vk)) {
                $script:failedHotkeys += "$str（区域 $($reg.name)）"
            }
        } else {
            $script:failedHotkeys += "$str（区域 $($reg.name) 格式非法）"
        }
    }
}
if ($script:failedHotkeys.Count) { Write-Log "启动时热键注册失败: $($script:failedHotkeys -join ', ')" }

# 托盘 & TSV 预加载 & HUD
New-TrayIcon
if ($script:Config.sequence.tsvPath) {
    Load-SequenceTsv -Path $script:Config.sequence.tsvPath -Silent $true | Out-Null
}
Update-Hud

# 首次运行引导配置
if (-not (Test-Path -LiteralPath $script:ConfigPath)) {
    Show-SettingsGUI
}

if ($script:failedHotkeys.Count) {
    Show-Balloon "以下热键注册失败: $($script:failedHotkeys -join ', ')（可在设置中更换）" 'warn'
}

[System.Windows.Forms.Application]::Run($script:HotkeyForm)

# --- 退出清理 ---
try {
    Stop-SeqAutoRun
    if ($script:autoTimer) { $script:autoTimer.Dispose() }
    if ($script:HudForm -and -not $script:HudForm.IsDisposed) { $script:HudForm.Dispose() }
    if ($script:notifyIcon) {
        $script:notifyIcon.Visible = $false
        $script:notifyIcon.Dispose()
    }
    if ($script:trayHicon -ne [IntPtr]::Zero) { [void][ScreenshotTool.CaptureService]::DestroyIconHandle($script:trayHicon) }
    if ($script:trayBitmap) { $script:trayBitmap.Dispose() }
    $script:Mutex.ReleaseMutex()
    $script:Mutex.Dispose()
} catch {
    Write-Log "退出清理异常: $($_.Exception.Message)"
}
