<#
.SYNOPSIS
    PowerShell 托盘截图工具（无管理员权限环境可用）
.DESCRIPTION
    - 全局热键：全屏 / 当前窗口 / 多个自定义固定区域（坐标与热键在设置中配置）
    - 每次截图默认写入剪切板，可选按「前缀_番号.ext」同时保存到指定目录
    - 托盘常驻后台，双击托盘或右键菜单可打开设置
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
    }
}

function Merge-Config($def, $c) {
    $format = if ($c.format -and ($c.format -ieq 'png' -or $c.format -ieq 'jpg')) { $c.format.ToLower() } else { $def.format }
    $pad = if ($null -ne $c.padWidth) { [int]$c.padWidth } else { $def.padWidth }
    if ($pad -lt 1) { $pad = 1 }
    if ($pad -gt 6) { $pad = 6 }
    $jpgQuality = if ($null -ne $c.jpgQuality) { [int]$c.jpgQuality } else { $def.jpgQuality }
    if ($jpgQuality -lt 10) { $jpgQuality = 10 }
    if ($jpgQuality -gt 100) { $jpgQuality = 100 }
    $saveToFile = $def.saveToFile
    if ($null -ne $c.saveToFile) {
        if ($c.saveToFile -is [bool]) { $saveToFile = [bool]$c.saveToFile }
        else { $saveToFile = (("$($c.saveToFile)" -ieq 'true') -or ("$($c.saveToFile)" -eq '1')) }
    }
    $showBalloon = $def.showBalloon
    if ($null -ne $c.showBalloon) {
        if ($c.showBalloon -is [bool]) { $showBalloon = [bool]$c.showBalloon }
        else { $showBalloon = (("$($c.showBalloon)" -ieq 'true') -or ("$($c.showBalloon)" -eq '1')) }
    }

    # 区域列表：新格式 regions 数组；旧格式单 region 自动迁移
    $regions = @()
    if ($c.regions) {
        $regions = @($c.regions) | ForEach-Object {
            [pscustomobject]@{
                name   = if ($_.name)   { [string]$_.name }   else { '区域' }
                x1     = if ($null -ne $_.x1) { [int]$_.x1 } else { 0 }
                y1     = if ($null -ne $_.y1) { [int]$_.y1 } else { 0 }
                x2     = if ($null -ne $_.x2) { [int]$_.x2 } else { 0 }
                y2     = if ($null -ne $_.y2) { [int]$_.y2 } else { 0 }
                hotkey = if ($null -ne $_.hotkey) { [string]$_.hotkey } else { '' }
            }
        }
    } elseif ($c.region) {
        $oldHk = if ($c.hotkeys -and $null -ne $c.hotkeys.PSObject.Properties['region']) { [string]$c.hotkeys.region } else { $def.regions[0].hotkey }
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

    # 显式保存为空字符串 "" 表示禁用该热键，不要回退到默认值
    $fullHk = if ($c.hotkeys -and $null -ne $c.hotkeys.PSObject.Properties['fullScreen']) { [string]$c.hotkeys.fullScreen } else { $def.hotkeys.fullScreen }
    $winHk  = if ($c.hotkeys -and $null -ne $c.hotkeys.PSObject.Properties['window'])     { [string]$c.hotkeys.window }     else { $def.hotkeys.window }

    return [pscustomobject]@{
        saveDir     = if ($c.saveDir)    { [string]$c.saveDir } else { $def.saveDir }
        prefix      = if ($c.prefix)     { [string]$c.prefix }  else { $def.prefix }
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
    $json = $script:Config | ConvertTo-Json -Depth 6
    [System.IO.File]::WriteAllText($script:ConfigPath, $json, (New-Object System.Text.UTF8Encoding($false)))
}

# ============================================================
# 热键字符串转换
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
            '^(Ctrl|Control)$' { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_CONTROL }
            '^Alt$'            { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_ALT }
            '^Shift$'          { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_SHIFT }
            '^Win$'            { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_WIN }
            default {
                if ($null -ne $vk) { return $null }   # 两个主键 → 非法
                if ($t -match '^[0-9]$') { $vk = 0x30 + [int]$t }   # "0"-"9"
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
    if ($Vk -ge 0x30 -and $Vk -le 0x39) { $parts.Add([string]($Vk - 0x30)) }
    else { $parts.Add(([System.Windows.Forms.Keys]$Vk).ToString()) }
    return ($parts -join '+')
}

# ============================================================
# 截图与保存（核心逻辑在 ScreenshotTool.Core.cs 的 CaptureService）
# ============================================================
function Show-Balloon {
    param([string]$Text, [string]$Type = 'info')
    # 关闭气泡开关后仅抑制成功类提示，警告/错误仍显示
    if ($Type -eq 'info' -and $script:Config -and -not $script:Config.showBalloon) { return }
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

function Capture-Save {
    param([int]$X, [int]$Y, [int]$W, [int]$H, [string]$SourceName)
    if ($W -le 0 -or $H -le 0) { return }
    try {
        $filePath = $null; $clipOk = $false
        [ScreenshotTool.CaptureService]::Capture(
            $X, $Y, $W, $H,
            $script:Config.saveDir, $script:Config.prefix, $script:Config.format,
            [int]$script:Config.jpgQuality, [int]$script:Config.padWidth,
            $script:Config.saveToFile,
            [ref]$filePath, [ref]$clipOk)
        if ($script:Config.saveToFile -and $filePath) {
            $msg = "$SourceName 已保存: $(Split-Path $filePath -Leaf)"
        } else {
            $msg = "$SourceName 已复制到剪切板"
        }
        if (-not $clipOk) { $msg += '（剪切板写入失败）' }
        Show-Balloon $msg 'info'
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

function Invoke-HotkeyAction {
    param([int]$Id)
    if ($Id -eq 1) { Invoke-CaptureFullScreen; return }
    if ($Id -eq 2) { Invoke-CaptureWindow; return }
    if ($Id -ge 100) { Invoke-CaptureRegion -Index ($Id - 100); return }
    Write-Log "未知热键 id: $Id"
}

# ============================================================
# 托盘
# ============================================================
function New-TrayIcon {
    # 运行时画一个 16x16 相机图标（GetHicon 共享位图像素，bitmap 必须保活到退出）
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
        $item.Add_Click({
            param($s, $e)
            Invoke-CaptureRegion -Index ([int]$s.Tag)
        })
        [void]$mRegion.DropDownItems.Add($item)
    }
    if ($regions.Count -eq 0) {
        $empty = New-Object System.Windows.Forms.ToolStripMenuItem('（无区域，请在设置中添加）')
        $empty.Enabled = $false
        [void]$mRegion.DropDownItems.Add($empty)
    }
    $mSep    = New-Object System.Windows.Forms.ToolStripSeparator
    $mSet    = New-Object System.Windows.Forms.ToolStripMenuItem('设置…')
    $mExit   = New-Object System.Windows.Forms.ToolStripMenuItem('退出')
    $mFull.Add_Click({ Invoke-CaptureFullScreen })
    $mWin.Add_Click({ Invoke-CaptureWindowDelayed })
    $mSet.Add_Click({ Show-SettingsGUI })
    $mExit.Add_Click({
        if ($script:SettingsForm -and -not $script:SettingsForm.IsDisposed) { $script:SettingsForm.Close() }
        $script:HotkeyForm.Close()
    })
    [void]$menu.Items.Add($mFull)
    [void]$menu.Items.Add($mWin)
    [void]$menu.Items.Add($mRegion)
    [void]$menu.Items.Add($mSep)
    [void]$menu.Items.Add($mSet)
    [void]$menu.Items.Add($mExit)
    $script:notifyIcon.ContextMenuStrip = $menu
    if ($oldMenu) { $oldMenu.Dispose() }
}

# ============================================================
# 设置 GUI（DPI 自适应 + GroupBox 分组布局）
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
        # 无修饰键时按 Backspace / Delete 清空（禁用热键）
        if ($mods -eq 0 -and ($e.KeyCode -eq [System.Windows.Forms.Keys]::Back -or $e.KeyCode -eq [System.Windows.Forms.Keys]::Delete)) {
            $s.Tag = ''; $s.Text = ''; return
        }
        # 纯修饰键按下时忽略，等待下一个主键（包含左右修饰键 virtual key）
        if ($main -in @(0x10, 0x11, 0x12, 0x5B, 0x5C, 0xA0, 0xA1, 0xA2, 0xA3, 0xA4, 0xA5)) { return }
        if ($mods -eq 0) {
            [void][System.Windows.Forms.MessageBox]::Show('请使用 Ctrl/Alt/Shift/Win 与一个键的组合，例如 Ctrl+Shift+F1。', '热键设置')
            return
        }
        $s.Tag = "$mods,$main"
        $s.Text = ConvertTo-HotkeyString $mods $main
    })
    return $box
}

function Set-NumValue {
    param($ctrl, $val)
    $ctrl.Value = [Math]::Max([int]$ctrl.Minimum, [Math]::Min([int]$ctrl.Maximum, [int]$val))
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
    # 加载期间抑制自动同步，避免字段赋值触发 Sync 把旧数据写回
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

function Show-SettingsGUI {
    # 已打开（可见）→ 激活
    if ($script:SettingsForm -and -not $script:SettingsForm.IsDisposed -and $script:SettingsForm.Visible) {
        $script:SettingsForm.Activate()
        return
    }
    # 残留的隐藏旧窗体 → 释放重建
    if ($script:SettingsForm -and -not $script:SettingsForm.IsDisposed) {
        $script:SettingsForm.Dispose()
        $script:SettingsForm = $null
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = '截图工具设置'
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $form.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)

    $gDpi = $form.CreateGraphics()
    try { $script:dpiScale = [double]$gDpi.DpiX / 96.0 } finally { $gDpi.Dispose() }
    if ($script:dpiScale -lt 1.0) { $script:dpiScale = 1.0 }

    $form.ClientSize = New-Object System.Drawing.Size((S 580), (S 604))
    $script:SettingsForm = $form

    # 深拷贝区域编辑副本：点「取消」不会污染内存中正在生效的 $script:Config.regions
    $script:editRegions = @($script:Config.regions | ForEach-Object { Copy-Region $_ })
    $script:syncingRegions = $false

    # ============================================================
    # 分组 1：基本与保存设置
    # ============================================================
    $grpSave = New-Object System.Windows.Forms.GroupBox
    $grpSave.Text = '基本与保存设置'
    $grpSave.Location = New-Object System.Drawing.Point((S 16), (S 12))
    $grpSave.Size = New-Object System.Drawing.Size((S 548), (S 198))
    $form.Controls.Add($grpSave)

    $script:chkSaveFile = New-Object System.Windows.Forms.CheckBox
    $script:chkSaveFile.Text = '保存图片到文件夹（关闭则仅复制到剪切板）'
    $script:chkSaveFile.Location = New-Object System.Drawing.Point((S 14), (S 24))
    $script:chkSaveFile.Size = New-Object System.Drawing.Size((S 520), (S 24))
    $script:chkSaveFile.Checked = [bool]$script:Config.saveToFile
    $script:chkSaveFile.Add_CheckedChanged({ Update-SaveFileFields })
    $grpSave.Controls.Add($script:chkSaveFile)

    $script:chkBalloon = New-Object System.Windows.Forms.CheckBox
    $script:chkBalloon.Text = '截图后显示气泡提示（关闭可静默截图）'
    $script:chkBalloon.Location = New-Object System.Drawing.Point((S 14), (S 52))
    $script:chkBalloon.Size = New-Object System.Drawing.Size((S 520), (S 24))
    $script:chkBalloon.Checked = [bool]$script:Config.showBalloon
    $grpSave.Controls.Add($script:chkBalloon)

    $grpSave.Controls.Add((New-FormLabel '保存目录:' 14 86 92 24))
    $script:txtDir = New-Object System.Windows.Forms.TextBox
    $script:txtDir.Location = New-Object System.Drawing.Point((S 112), (S 85))
    $script:txtDir.Size = New-Object System.Drawing.Size((S 274), (S 24))
    $script:txtDir.Text = $script:Config.saveDir
    $grpSave.Controls.Add($script:txtDir)

    $script:btnBrowse = New-Object System.Windows.Forms.Button
    $script:btnBrowse.Text = '浏览…'
    $script:btnBrowse.Location = New-Object System.Drawing.Point((S 394), (S 84))
    $script:btnBrowse.Size = New-Object System.Drawing.Size((S 66), (S 26))
    $script:btnBrowse.Add_Click({
        $d = New-Object System.Windows.Forms.FolderBrowserDialog
        $d.Description = '选择截图保存目录'
        if (Test-Path -LiteralPath $script:txtDir.Text) { $d.SelectedPath = $script:txtDir.Text }
        try {
            if ($d.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                $script:txtDir.Text = $d.SelectedPath
            }
        } finally {
            $d.Dispose()
        }
    })
    $grpSave.Controls.Add($script:btnBrowse)

    $script:btnOpenDir = New-Object System.Windows.Forms.Button
    $script:btnOpenDir.Text = '打开'
    $script:btnOpenDir.Location = New-Object System.Drawing.Point((S 468), (S 84))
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

    $grpSave.Controls.Add((New-FormLabel '文件名前缀:' 14 120 92 24))
    $script:txtPrefix = New-Object System.Windows.Forms.TextBox
    $script:txtPrefix.Location = New-Object System.Drawing.Point((S 112), (S 119))
    $script:txtPrefix.Size = New-Object System.Drawing.Size((S 140), (S 24))
    $script:txtPrefix.Text = $script:Config.prefix
    $script:txtPrefix.Add_TextChanged({ Update-FilenamePreview })
    $grpSave.Controls.Add($script:txtPrefix)

    $script:lblFilenamePreview = New-FormLabel '' 264 120 270 24 $true
    $grpSave.Controls.Add($script:lblFilenamePreview)

    $grpSave.Controls.Add((New-FormLabel '图片格式:' 14 154 92 24))
    $script:comboFormat = New-Object System.Windows.Forms.ComboBox
    $script:comboFormat.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:comboFormat.Location = New-Object System.Drawing.Point((S 112), (S 153))
    $script:comboFormat.Size = New-Object System.Drawing.Size((S 80), (S 24))
    [void]$script:comboFormat.Items.Add('PNG')
    [void]$script:comboFormat.Items.Add('JPG')
    $script:comboFormat.SelectedItem = if ($script:Config.format -ieq 'jpg') { 'JPG' } else { 'PNG' }
    $grpSave.Controls.Add($script:comboFormat)

    $grpSave.Controls.Add((New-FormLabel 'JPG 质量:' 208 154 68 24))
    $script:trackQuality = New-Object System.Windows.Forms.TrackBar
    $script:trackQuality.AutoSize = $false
    $script:trackQuality.Minimum = 10; $script:trackQuality.Maximum = 100
    $script:trackQuality.SmallChange = 5; $script:trackQuality.LargeChange = 10
    $script:trackQuality.TickFrequency = 10
    $script:trackQuality.Location = New-Object System.Drawing.Point((S 278), (S 154))
    $script:trackQuality.Size = New-Object System.Drawing.Size((S 110), (S 24))
    $v = [int]$script:Config.jpgQuality; if ($v -lt 10) { $v = 10 }; if ($v -gt 100) { $v = 100 }
    $script:trackQuality.Value = $v
    $grpSave.Controls.Add($script:trackQuality)

    $script:lblQualityVal = New-FormLabel "$($script:trackQuality.Value)%" 392 154 40 24
    $grpSave.Controls.Add($script:lblQualityVal)
    $script:trackQuality.Add_Scroll({
        param($s, $e)
        $script:lblQualityVal.Text = "$($s.Value)%"
    })
    $script:comboFormat.Add_SelectedIndexChanged({
        $isJpg = ($script:comboFormat.SelectedItem.ToString() -ieq 'JPG')
        $script:trackQuality.Enabled = $script:chkSaveFile.Checked -and $isJpg
        $script:lblQualityVal.Enabled = $script:trackQuality.Enabled
        Update-FilenamePreview
    })

    $grpSave.Controls.Add((New-FormLabel '补零:' 438 154 38 24))
    $script:numPad = New-Object System.Windows.Forms.NumericUpDown
    $script:numPad.Location = New-Object System.Drawing.Point((S 478), (S 153))
    $script:numPad.Size = New-Object System.Drawing.Size((S 56), (S 24))
    $script:numPad.Minimum = 1; $script:numPad.Maximum = 6
    $script:numPad.Value = [int]$script:Config.padWidth
    $script:numPad.Add_ValueChanged({ Update-FilenamePreview })
    $grpSave.Controls.Add($script:numPad)

    # ============================================================
    # 分组 2：全局热键
    # ============================================================
    $grpHotkeys = New-Object System.Windows.Forms.GroupBox
    $grpHotkeys.Text = '全局热键'
    $grpHotkeys.Location = New-Object System.Drawing.Point((S 16), (S 222))
    $grpHotkeys.Size = New-Object System.Drawing.Size((S 548), (S 96))
    $form.Controls.Add($grpHotkeys)

    $script:HotkeyBoxes = @{ fullScreen = $null; window = $null }
    $grpHotkeys.Controls.Add((New-FormLabel '全屏热键:' 14 26 92 24))
    $script:HotkeyBoxes.fullScreen = New-HotkeyBox ($script:Config.hotkeys.fullScreen)
    $script:HotkeyBoxes.fullScreen.Location = New-Object System.Drawing.Point((S 112), (S 25))
    $script:HotkeyBoxes.fullScreen.Size = New-Object System.Drawing.Size((S 190), (S 24))
    $grpHotkeys.Controls.Add($script:HotkeyBoxes.fullScreen)

    $grpHotkeys.Controls.Add((New-FormLabel '窗口热键:' 14 58 92 24))
    $script:HotkeyBoxes.window = New-HotkeyBox ($script:Config.hotkeys.window)
    $script:HotkeyBoxes.window.Location = New-Object System.Drawing.Point((S 112), (S 57))
    $script:HotkeyBoxes.window.Size = New-Object System.Drawing.Size((S 190), (S 24))
    $grpHotkeys.Controls.Add($script:HotkeyBoxes.window)

    $lblHkHint = New-FormLabel ("单击输入框后按下组合键；`r`n按退格键 / Delete 清空表示禁用。") 316 24 218 56 $true
    $grpHotkeys.Controls.Add($lblHkHint)

    # ============================================================
    # 分组 3：固定区域
    # ============================================================
    $grpRegions = New-Object System.Windows.Forms.GroupBox
    $grpRegions.Text = '固定区域（可配置多个，各自绑定热键）'
    $grpRegions.Location = New-Object System.Drawing.Point((S 16), (S 330))
    $grpRegions.Size = New-Object System.Drawing.Size((S 548), (S 216))
    $form.Controls.Add($grpRegions)

    $script:listRegions = New-Object System.Windows.Forms.ListBox
    $script:listRegions.Location = New-Object System.Drawing.Point((S 14), (S 24))
    $script:listRegions.Size = New-Object System.Drawing.Size((S 416), (S 90))
    $script:listRegions.Add_SelectedIndexChanged({
        if (-not $script:syncingRegions) { Load-RegionFields $script:listRegions.SelectedIndex }
    })
    $grpRegions.Controls.Add($script:listRegions)

    $btnAddRegion = New-Object System.Windows.Forms.Button
    $btnAddRegion.Text = '添加区域'
    $btnAddRegion.Location = New-Object System.Drawing.Point((S 442), (S 24))
    $btnAddRegion.Size = New-Object System.Drawing.Size((S 92), (S 28))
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
    $script:btnDelRegion.Location = New-Object System.Drawing.Point((S 442), (S 58))
    $script:btnDelRegion.Size = New-Object System.Drawing.Size((S 92), (S 28))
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

    $grpRegions.Controls.Add((New-FormLabel '区域名称:' 14 124 68 24))
    $script:txtRegionName = New-Object System.Windows.Forms.TextBox
    $script:txtRegionName.Location = New-Object System.Drawing.Point((S 86), (S 123))
    $script:txtRegionName.Size = New-Object System.Drawing.Size((S 160), (S 24))
    $grpRegions.Controls.Add($script:txtRegionName)

    $grpRegions.Controls.Add((New-FormLabel '区域热键:' 262 124 68 24))
    $script:boxRegionHotkey = New-HotkeyBox ''
    $script:boxRegionHotkey.Location = New-Object System.Drawing.Point((S 334), (S 123))
    $script:boxRegionHotkey.Size = New-Object System.Drawing.Size((S 200), (S 24))
    $grpRegions.Controls.Add($script:boxRegionHotkey)

    $grpRegions.Controls.Add((New-FormLabel '左上角:' 14 158 54 24))
    $script:numX1 = New-Object System.Windows.Forms.NumericUpDown
    $script:numY1 = New-Object System.Windows.Forms.NumericUpDown
    $script:numX1.Location = New-Object System.Drawing.Point((S 72), (S 157))
    $script:numX1.Size = New-Object System.Drawing.Size((S 78), (S 24))
    $script:numX1.Minimum = -20000; $script:numX1.Maximum = 20000
    $script:numY1.Location = New-Object System.Drawing.Point((S 156), (S 157))
    $script:numY1.Size = New-Object System.Drawing.Size((S 78), (S 24))
    $script:numY1.Minimum = -20000; $script:numY1.Maximum = 20000
    $grpRegions.Controls.Add($script:numX1)
    $grpRegions.Controls.Add($script:numY1)

    $grpRegions.Controls.Add((New-FormLabel '右下角:' 254 158 54 24))
    $script:numX2 = New-Object System.Windows.Forms.NumericUpDown
    $script:numY2 = New-Object System.Windows.Forms.NumericUpDown
    $script:numX2.Location = New-Object System.Drawing.Point((S 312), (S 157))
    $script:numX2.Size = New-Object System.Drawing.Size((S 78), (S 24))
    $script:numX2.Minimum = -20000; $script:numX2.Maximum = 20000
    $script:numY2.Location = New-Object System.Drawing.Point((S 396), (S 157))
    $script:numY2.Size = New-Object System.Drawing.Size((S 78), (S 24))
    $script:numY2.Minimum = -20000; $script:numY2.Maximum = 20000
    $grpRegions.Controls.Add($script:numX2)
    $grpRegions.Controls.Add($script:numY2)

    $script:lblRegionSize = New-FormLabel '' 14 188 520 20 $true
    $grpRegions.Controls.Add($script:lblRegionSize)

    # 区域编辑自动同步回当前编辑副本并刷新列表显示
    $script:txtRegionName.Add_TextChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })
    $script:numX1.Add_ValueChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })
    $script:numY1.Add_ValueChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })
    $script:numX2.Add_ValueChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })
    $script:numY2.Add_ValueChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })
    $script:boxRegionHotkey.Add_TextChanged({ Sync-RegionFields $script:listRegions.SelectedIndex })

    # 初始化状态
    Refresh-RegionList -SelectIndex 0
    Update-FilenamePreview
    Update-SaveFileFields

    # ============================================================
    # 底部操作按钮（右对齐）
    # ============================================================
    $script:btnSave = New-Object System.Windows.Forms.Button
    $script:btnSave.Text = '保存'
    $script:btnSave.Location = New-Object System.Drawing.Point((S 376), (S 558))
    $script:btnSave.Size = New-Object System.Drawing.Size((S 90), (S 30))
    $form.Controls.Add($script:btnSave)

    $script:btnCancel = New-Object System.Windows.Forms.Button
    $script:btnCancel.Text = '取消'
    $script:btnCancel.Location = New-Object System.Drawing.Point((S 474), (S 558))
    $script:btnCancel.Size = New-Object System.Drawing.Size((S 90), (S 30))
    $script:btnCancel.Add_Click({ $script:SettingsForm.Close() })
    $form.Controls.Add($script:btnCancel)

    # --- 保存逻辑 ---
    $script:btnSave.Add_Click({
        # 1) 把当前选中区域编辑框写回编辑数组
        if ($script:listRegions.SelectedIndex -ge 0) { Sync-RegionFields $script:listRegions.SelectedIndex }

        $saveToFile = $script:chkSaveFile.Checked

        # 2) 保存目录/前缀校验（仅开启保存到文件时）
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

        # 3) 格式 / 质量 / 补零
        $format = if ($saveToFile) { $script:comboFormat.SelectedItem.ToString().ToLower() } else { $script:Config.format }
        $jpgQuality = if ($saveToFile) { [int]$script:trackQuality.Value } else { $script:Config.jpgQuality }
        $pad = if ($saveToFile) { [int]$script:numPad.Value } else { $script:Config.padWidth }

        # 4) 区域校验（右下角 > 左上角）
        $regions = @($script:editRegions | ForEach-Object { Copy-Region $_ })
        if ($regions.Count -eq 0) { [void][System.Windows.Forms.MessageBox]::Show('请至少添加一个区域。', '截图工具'); return }
        foreach ($reg in $regions) {
            if (([int]$reg.x2 -le [int]$reg.x1) -or ([int]$reg.y2 -le [int]$reg.y1)) {
                [void][System.Windows.Forms.MessageBox]::Show("区域 '$($reg.name)' 坐标无效：右下角必须大于左上角。", '截图工具'); return
            }
        }

        # 5) 热键收集 + 去重
        $idMap = @{ fullScreen = 1; window = 2 }
        $newHotkeys = @{ fullScreen = ''; window = '' }
        $seen = @{}
        foreach ($key in @('fullScreen', 'window')) {
            $box = $script:HotkeyBoxes[$key]
            if ($box.Tag) {
                $parts = $box.Tag -split ','
                $s = ConvertTo-HotkeyString ([uint32]$parts[0]) ([uint32]$parts[1])
                if ($seen.ContainsKey($s)) { [void][System.Windows.Forms.MessageBox]::Show("热键重复: $s", '截图工具'); return }
                $seen[$s] = $true
                $newHotkeys[$key] = $s
            }
        }
        $regionHkList = @()
        foreach ($reg in $regions) {
            $s = $reg.hotkey
            if ($s) {
                if ($seen.ContainsKey($s)) { [void][System.Windows.Forms.MessageBox]::Show("热键重复: $s（区域 $($reg.name)）", '截图工具'); return }
                $seen[$s] = $true
            }
            $regionHkList += $s
        }

        # 6) 应用热键（失败则回滚到旧配置，不保存）
        $oldStrings = @{ fullScreen = $script:Config.hotkeys.fullScreen; window = $script:Config.hotkeys.window }
        $oldRegionHotkeys = @()
        foreach ($r in @($script:Config.regions)) { $oldRegionHotkeys += $r.hotkey }
        try {
            foreach ($key in @('fullScreen', 'window')) {
                $s = $newHotkeys[$key]
                if ($s) {
                    $p = ConvertFrom-HotkeyString $s
                    if (-not $p) { throw "热键格式无效: $s" }
                    if (-not $script:HotkeyForm.ApplyHotkey($idMap[$key], $p.Mods, $p.Vk)) { throw "热键不可用（可能被其他程序占用）: $s" }
                } else { $script:HotkeyForm.UnapplyHotkey($idMap[$key]) }
            }
            # 若区域数量减少，先注销多余的旧热键 ID
            for ($i = $regions.Count; $i -lt $oldRegionHotkeys.Count; $i++) {
                $script:HotkeyForm.UnapplyHotkey(100 + $i)
            }
            for ($i = 0; $i -lt $regions.Count; $i++) {
                $s = $regionHkList[$i]
                if ($s) {
                    $p = ConvertFrom-HotkeyString $s
                    if (-not $p) { throw "热键格式无效: $s" }
                    if (-not $script:HotkeyForm.ApplyHotkey(100 + $i, $p.Mods, $p.Vk)) { throw "热键不可用（可能被其他程序占用）: $s（区域 $($regions[$i].name)）" }
                } else { $script:HotkeyForm.UnapplyHotkey(100 + $i) }
            }
        } catch {
            # 回滚：全部注销后按旧配置重新注册
            $maxBoth = [Math]::Max($oldRegionHotkeys.Count, $regions.Count)
            for ($i = 0; $i -lt $maxBoth; $i++) { $script:HotkeyForm.UnapplyHotkey(100 + $i) }
            foreach ($key in @('fullScreen', 'window')) { $script:HotkeyForm.UnapplyHotkey($idMap[$key]) }
            foreach ($key in @('fullScreen', 'window')) {
                $old = $oldStrings[$key]
                if ($old) { $p = ConvertFrom-HotkeyString $old; if ($p) { $script:HotkeyForm.ApplyHotkey($idMap[$key], $p.Mods, $p.Vk) } }
            }
            for ($i = 0; $i -lt $oldRegionHotkeys.Count; $i++) {
                $old = $oldRegionHotkeys[$i]
                if ($old) { $p = ConvertFrom-HotkeyString $old; if ($p) { $script:HotkeyForm.ApplyHotkey(100 + $i, $p.Mods, $p.Vk) } }
            }
            [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, '截图工具', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            return
        }

        # 7) 提交配置
        $script:Config.saveToFile = $saveToFile
        $script:Config.showBalloon = $script:chkBalloon.Checked
        if ($saveToFile) {
            $script:Config.saveDir = $dir
            $script:Config.prefix = $prefix
        }
        $script:Config.format = $format
        $script:Config.jpgQuality = $jpgQuality
        $script:Config.padWidth = $pad
        $script:Config.hotkeys.fullScreen = $newHotkeys.fullScreen
        $script:Config.hotkeys.window = $newHotkeys.window
        for ($i = 0; $i -lt $regions.Count; $i++) { $regions[$i].hotkey = $regionHkList[$i] }
        $script:Config.regions = $regions
        try { Save-Config }
        catch {
            Write-Log "保存配置失败: $($_.Exception.ToString())"
            [void][System.Windows.Forms.MessageBox]::Show("保存配置文件失败: $($_.Exception.Message)", '截图工具', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            return
        }
        $script:SettingsForm.Close()
        Build-TrayMenu
        Show-Balloon '设置已保存'
    })

    [void]$form.ShowDialog()
    # 对话框关闭后仅隐藏不销毁，这里显式释放，保证下次重新创建
    $script:SettingsForm.Dispose()
    $script:SettingsForm = $null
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

    # 配置合并：空热键保留 + jpgQuality 边界裁剪 + 区域深拷贝
    $def = Get-DefaultConfig
    $custom = [pscustomobject]@{
        jpgQuality = 150
        hotkeys    = [pscustomobject]@{ fullScreen = ''; window = 'Ctrl+Alt+W' }
    }
    $merged = Merge-Config $def $custom
    Assert-True ($merged.hotkeys.fullScreen -eq '') "空 fullScreen 热键不被默认值覆盖"
    Assert-True ($merged.hotkeys.window -eq 'Ctrl+Alt+W') "自定义 window 热键保留"
    Assert-True ($merged.jpgQuality -eq 100) "jpgQuality 超上限裁剪到 100"

    $origReg = [pscustomobject]@{ name = '原区域'; x1 = 10; y1 = 20; x2 = 100; y2 = 200; hotkey = 'Ctrl+1' }
    $cloneReg = Copy-Region $origReg
    $cloneReg.name = '已修改'
    Assert-True ($origReg.name -eq '原区域') "Copy-Region 深拷贝隔离原对象"

    # 热键解析/格式化
    $p = ConvertFrom-HotkeyString 'Ctrl+Shift+F1'
    Assert-True ($null -ne $p -and $p.Mods -eq 6 -and $p.Vk -eq 0x70) "解析 Ctrl+Shift+F1"
    Assert-True ((ConvertTo-HotkeyString 6 0x70) -eq 'Ctrl+Shift+F1') "格式化 Ctrl+Shift+F1"
    $p2 = ConvertFrom-HotkeyString 'Win+0'
    Assert-True ($null -ne $p2 -and $p2.Mods -eq 8 -and $p2.Vk -eq 0x30) "解析 Win+0 (vk=0x30)"
    Assert-True ((ConvertTo-HotkeyString 8 0x30) -eq 'Win+0') "格式化 Win+0"
    Assert-True ($null -eq (ConvertFrom-HotkeyString 'Ctrl+Alt')) "缺主键 -> null"
    Assert-True ($null -eq (ConvertFrom-HotkeyString 'Ctrl+F1+F2')) "多主键 -> null"

    # 隐藏窗 + 热键注册
    $f = New-Object ScreenshotTool.HotkeyForm
    $null = $f.Handle
    $okReg = $f.ApplyHotkey(99, 7, 0x7B)   # Ctrl+Alt+Shift+F12
    Assert-True $okReg "RegisterHotKey(隐藏窗) 成功"
    Assert-True (-not $f.Visible) "隐藏窗不可见"
    $f.UnapplyHotkey(99)
    $f.Dispose()

    # 番号命名 + 完整截屏链路（C# CaptureService，写入真实剪贴板 + 临时目录）
    $tmp = Join-Path $env:TEMP ('ScreenshotToolTest_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tmp | Out-Null
    Set-Content -LiteralPath (Join-Path $tmp 'shot_0003.png') -Value 'x'
    $fp = $null; $ck = $false
    [ScreenshotTool.CaptureService]::Capture(0, 0, 100, 80, $tmp, 'shot', 'png', 90, 4, $true, [ref]$fp, [ref]$ck)
    Assert-True ((Split-Path $fp -Leaf) -eq 'shot_0004.png') "已有 0003 -> 从 0004 开始"
    Assert-True $ck "剪切板写入成功"
    $fp2 = $null; $ck2 = $false
    [ScreenshotTool.CaptureService]::Capture(0, 0, 100, 80, $tmp, 'shot', 'jpg', 50, 4, $true, [ref]$fp2, [ref]$ck2)
    Assert-True ((Split-Path $fp2 -Leaf) -eq 'shot_0005.jpg') "png 后切 jpg -> 0005.jpg（番号跨格式连续）"
    Assert-True (Test-Path -LiteralPath $fp2) "jpg 文件已生成"
    $fp3 = $null; $ck3 = $false
    [ScreenshotTool.CaptureService]::Capture(0, 0, 100, 80, $tmp, 'a.b', 'png', 90, 4, $true, [ref]$fp3, [ref]$ck3)
    Assert-True ((Split-Path $fp3 -Leaf) -eq 'a.b_0001.png') "前缀含点转义 -> a.b_0001"

    # 不保存文件模式（仅剪切板）
    $fp4 = $null; $ck4 = $false
    [ScreenshotTool.CaptureService]::Capture(0, 0, 100, 80, $tmp, 'x', 'png', 90, 4, $false, [ref]$fp4, [ref]$ck4)
    Assert-True ($null -eq $fp4) "saveToFile=false -> 不生成文件"
    Assert-True $ck4 "saveToFile=false -> 剪切板仍写入"

    # 区域热键分发（新 id=100）+ 多区域索引
    $script:Config = Get-DefaultConfig
    $script:Config.saveToFile = $true
    $script:Config.saveDir = $tmp
    $script:Config.prefix = 'region'
    $script:Config.format = 'png'
    $script:Config.padWidth = 4
    $script:Config.regions = @(
        [pscustomobject]@{ name = '测试区'; x1 = 0; y1 = 0; x2 = 120; y2 = 80; hotkey = 'Ctrl+Shift+F9' }
    )
    Invoke-HotkeyAction -Id 100
    Assert-True (Test-Path (Join-Path $tmp 'region_0001.png')) "区域热键 id=100 分发 -> 生成文件"
    $script:Config.regions = @($script:Config.regions) + @([pscustomobject]@{ name = '测试区2'; x1 = 10; y1 = 10; x2 = 60; y2 = 50; hotkey = '' })
    Invoke-CaptureRegion -Index 1
    Assert-True (Test-Path (Join-Path $tmp 'region_0002.png')) "第二区域索引 -> 生成文件"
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
    # 类型已在本会话加载过，校验是否为最新版（Capture 应含 saveToFile 参数）
    $cap = [ScreenshotTool.CaptureService].GetMethod('Capture')
    $hasSaveToFile = $false
    if ($null -ne $cap) {
        foreach ($pp in $cap.GetParameters()) { if ($pp.Name -eq 'saveToFile') { $hasSaveToFile = $true } }
    }
    if (-not $hasSaveToFile) {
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

$script:SettingsForm = $null
$script:HotkeyForm = $null
$script:notifyIcon = $null
$script:trayBitmap = $null
$script:trayHicon = [IntPtr]::Zero
$script:failedHotkeys = @()

# 隐藏消息窗 + 注册热键
$script:HotkeyForm = New-Object ScreenshotTool.HotkeyForm
$script:HotkeyForm.Add_HotkeyPressed({
    param($s, $e)
    try { Invoke-HotkeyAction $e.Id }
    catch { Write-Log "热键处理异常: $($_.Exception.ToString())" }
})
$null = $script:HotkeyForm.Handle
$idMap = @{ fullScreen = 1; window = 2 }
foreach ($key in @('fullScreen', 'window')) {
    $str = $script:Config.hotkeys.($key)
    if ($str) {
        $p = ConvertFrom-HotkeyString $str
        if ($p) {
            if (-not $script:HotkeyForm.ApplyHotkey($idMap[$key], $p.Mods, $p.Vk)) {
                $script:failedHotkeys += "$str（$key）"
            }
        } else {
            $script:failedHotkeys += "$str（格式非法）"
        }
    }
}
# 各区域热键：id = 100 + 索引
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

# 托盘
New-TrayIcon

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
