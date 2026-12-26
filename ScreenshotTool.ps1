<#
.SYNOPSIS
    PowerShell 托盘截图工具（无管理员权限环境可用）
.DESCRIPTION
    - 三个全局热键：全屏 / 当前窗口 / 固定区域（坐标在设置中配置）
    - 每次截图：写入剪切板 + 按「前缀_番号.ext」保存到指定目录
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
# C# 代码块：Win32 P/Invoke + 隐藏消息窗
# ============================================================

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

function Get-DefaultConfig {
    $pictures = [Environment]::GetFolderPath('MyPictures')
    $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen
    return [pscustomobject]@{
        saveDir    = Join-Path $pictures 'Screenshots'
        prefix     = 'shot'
        saveToFile = $false
        showBalloon = $true
        format     = 'png'
        jpgQuality = 90
        padWidth   = 4
        hotkeys    = [pscustomobject]@{
            fullScreen = 'Ctrl+Shift+F1'
            window     = 'Ctrl+Shift+F2'
        }
        regions    = @(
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
    $format = if ($c.format -and ($c.format -ieq 'png' -or $c.format -ieq 'jpg')) { $c.format } else { $def.format }
    $pad = if ($null -ne $c.padWidth) { [int]$c.padWidth } else { $def.padWidth }
    if ($pad -lt 1) { $pad = 1 }
    if ($pad -gt 6) { $pad = 6 }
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
                name   = if ($_.name)   { $_.name }   else { '区域' }
                x1     = if ($null -ne $_.x1) { [int]$_.x1 } else { 0 }
                y1     = if ($null -ne $_.y1) { [int]$_.y1 } else { 0 }
                x2     = if ($null -ne $_.x2) { [int]$_.x2 } else { 0 }
                y2     = if ($null -ne $_.y2) { [int]$_.y2 } else { 0 }
                hotkey = if ($_.hotkey) { $_.hotkey } else { '' }
            }
        }
    } elseif ($c.region) {
        $oldHk = if ($c.hotkeys -and $c.hotkeys.region) { $c.hotkeys.region } else { $def.regions[0].hotkey }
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

    return [pscustomobject]@{
        saveDir    = if ($c.saveDir)    { $c.saveDir }    else { $def.saveDir }
        prefix     = if ($c.prefix)     { $c.prefix }     else { $def.prefix }
        saveToFile = $saveToFile
        format     = $format
        jpgQuality = if ($null -ne $c.jpgQuality) { [int]$c.jpgQuality } else { $def.jpgQuality }
        padWidth   = $pad
        showBalloon = $showBalloon
        hotkeys    = [pscustomobject]@{
            fullScreen = if ($c.hotkeys -and $c.hotkeys.fullScreen) { $c.hotkeys.fullScreen } else { $def.hotkeys.fullScreen }
            window     = if ($c.hotkeys -and $c.hotkeys.window)     { $c.hotkeys.window }     else { $def.hotkeys.window }
        }
        regions    = $regions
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
# 热键字符串 转换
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
# 番号命名（已下沉到 C# CaptureService，见 ScreenshotTool.Core.cs）
# ============================================================

# ============================================================
# 截图与保存（截屏/剪切板/保存逻辑在 C# CaptureService）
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
    $g.Clear([System.Drawing.Color]::Transparent)
    $body = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(52, 120, 216))
    $g.FillRectangle($body, 2, 4, 12, 9)
    $g.FillRectangle($body, 5, 2, 4, 2)
    $lens = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $g.FillEllipse($lens, 5, 6, 6, 5)
    $core = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(30, 80, 145))
    $g.FillEllipse($core, 6, 7, 4, 3)
    $g.Dispose()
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
    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    $menu.Font = New-Object System.Drawing.Font('Microsoft YaHei', 9)
    $mFull   = New-Object System.Windows.Forms.ToolStripMenuItem('截取全屏')
    $mWin    = New-Object System.Windows.Forms.ToolStripMenuItem('截取当前窗口')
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
}

# ============================================================
# 设置 GUI
# ============================================================
function New-FormLabel {
    param([string]$Text, [int]$X, [int]$Y, [int]$Width = 130, [int]$Height = 24, [bool]$Gray = $false)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    $l.Size = New-Object System.Drawing.Size($Width, $Height)
    $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $l.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    if ($Gray) { $l.ForeColor = [System.Drawing.Color]::Gray }
    return $l
}

function New-HotkeyBox {
    param([string]$InitialText)
    $box = New-Object System.Windows.Forms.TextBox
    $box.ReadOnly = $true
    $box.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $box.Text = $InitialText
    $p = ConvertFrom-HotkeyString $InitialText
    $box.Tag = if ($p) { "$($p.Mods),$($p.Vk)" } else { '' }
    $box.Add_KeyDown({
        param($s, $e)
        $e.SuppressKeyPress = $true
        if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Back -or $e.KeyCode -eq [System.Windows.Forms.Keys]::Delete) {
            $s.Tag = ''; $s.Text = ''; return
        }
        $mods = [uint32]0
        if ($e.Control) { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_CONTROL }
        if ($e.Alt)     { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_ALT }
        if ($e.Shift)   { $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_SHIFT }
        if ([ScreenshotTool.CaptureService]::IsWinKeyDown()) {
            $mods = $mods -bor [ScreenshotTool.NativeMethods]::MOD_WIN
        }
        $main = [int]$e.KeyCode -band 0xFFFF
        # 纯修饰键按下时忽略，等待下一个键
        if ($main -eq 0x10 -or $main -eq 0x11 -or $main -eq 0x12 -or $main -eq 0x5B -or $main -eq 0x5C) { return }
        if ($mods -eq 0) {
            [System.Windows.Forms.MessageBox]::Show('请使用 Ctrl/Alt/Shift/Win 与一个键的组合，例如 Ctrl+Shift+F1。', '热键设置')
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

function Update-SaveFileFields {
    $en = $script:chkSaveFile.Checked
    $script:txtDir.Enabled = $en
    $script:btnBrowse.Enabled = $en
    $script:txtPrefix.Enabled = $en
    $script:comboFormat.Enabled = $en
    $script:trackQuality.Enabled = $en -and ($script:comboFormat.SelectedItem.ToString() -ieq 'JPG')
    $script:lblQualityVal.Enabled = $script:trackQuality.Enabled
    $script:numPad.Enabled = $en
}

function Refresh-RegionList {
    $script:listRegions.Items.Clear()
    foreach ($reg in @($script:editRegions)) {
        $label = $reg.name
        if ($reg.hotkey) { $label += " ($($reg.hotkey))" }
        [void]$script:listRegions.Items.Add($label)
    }
    if ($script:listRegions.Items.Count -gt 0) { $script:listRegions.SelectedIndex = 0 }
}

function Load-RegionFields {
    param([int]$Index)
    if ($Index -lt 0 -or $Index -ge @($script:editRegions).Count) { return }
    # 加载期间抑制自动同步，避免字段赋值触发 Sync 把错误数据写回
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
}

function Sync-RegionFields {
    param([int]$Index)
    if ($script:syncingRegions) { return }
    if ($Index -lt 0 -or $Index -ge @($script:editRegions).Count) { return }
    $reg = $script:editRegions[$Index]
    $reg.name = $script:txtRegionName.Text.Trim()
    if (-not $reg.name) { $reg.name = "区域$($Index + 1)" }
    $reg.x1 = [int]$script:numX1.Value
    $reg.y1 = [int]$script:numY1.Value
    $reg.x2 = [int]$script:numX2.Value
    $reg.y2 = [int]$script:numY2.Value
    if ($script:boxRegionHotkey.Tag) {
        $parts = $script:boxRegionHotkey.Tag -split ','
        $reg.hotkey = ConvertTo-HotkeyString ([uint32]$parts[0]) ([uint32]$parts[1])
    } else { $reg.hotkey = '' }
}

function Show-SettingsGUI {
    # 已打开（可见）→ 激活
    if ($script:SettingsForm -and -not $script:SettingsForm.IsDisposed -and $script:SettingsForm.Visible) {
        $script:SettingsForm.Activate()
        return
    }
    # 残留的隐藏旧窗体（ShowDialog 关闭后只是隐藏不销毁）→ 释放重建
    if ($script:SettingsForm -and -not $script:SettingsForm.IsDisposed) {
        $script:SettingsForm.Dispose()
        $script:SettingsForm = $null
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = '截图工具设置'
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.ClientSize = New-Object System.Drawing.Size(560, 570)
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $form.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $script:SettingsForm = $form

    # 区域编辑用副本（保存时提交，取消则丢弃）；syncingRegions 为自动同步的重入抑制标志
    $script:editRegions = @($script:Config.regions)
    $script:syncingRegions = $false

    # --- 保存到文件夹开关 ---
    $script:chkSaveFile = New-Object System.Windows.Forms.CheckBox
    $script:chkSaveFile.Text = '保存图片到文件夹（关闭则仅复制到剪切板）'
    $script:chkSaveFile.Location = New-Object System.Drawing.Point(16, 10)
    $script:chkSaveFile.Size = New-Object System.Drawing.Size(528, 26)
    $script:chkSaveFile.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $script:chkSaveFile.Checked = [bool]$script:Config.saveToFile
    $script:chkSaveFile.Add_CheckedChanged({ Update-SaveFileFields })
    $form.Controls.Add($script:chkSaveFile)

    # --- 气泡提示开关 ---
    $script:chkBalloon = New-Object System.Windows.Forms.CheckBox
    $script:chkBalloon.Text = '截图后显示气泡提示（关闭可静默截图）'
    $script:chkBalloon.Location = New-Object System.Drawing.Point(16, 36)
    $script:chkBalloon.Size = New-Object System.Drawing.Size(528, 26)
    $script:chkBalloon.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $script:chkBalloon.Checked = [bool]$script:Config.showBalloon
    $form.Controls.Add($script:chkBalloon)

    # --- 保存目录 ---
    $form.Controls.Add((New-FormLabel '保存目录:' 16 70 90 26))
    $script:txtDir = New-Object System.Windows.Forms.TextBox
    $script:txtDir.Location = New-Object System.Drawing.Point(110, 68)
    $script:txtDir.Size = New-Object System.Drawing.Size(300, 26)
    $script:txtDir.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $script:txtDir.Text = $script:Config.saveDir
    $form.Controls.Add($script:txtDir)
    $script:btnBrowse = New-Object System.Windows.Forms.Button
    $script:btnBrowse.Text = '浏览…'
    $script:btnBrowse.Location = New-Object System.Drawing.Point(420, 68)
    $script:btnBrowse.Size = New-Object System.Drawing.Size(70, 26)
    $script:btnBrowse.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $script:btnBrowse.Add_Click({
        $d = New-Object System.Windows.Forms.FolderBrowserDialog
        $d.Description = '选择截图保存目录'
        if (Test-Path -LiteralPath $script:txtDir.Text) { $d.SelectedPath = $script:txtDir.Text }
        if ($d.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $script:txtDir.Text = $d.SelectedPath
        }
    })
    $form.Controls.Add($script:btnBrowse)

    # --- 文件名前缀 ---
    $form.Controls.Add((New-FormLabel '文件名前缀:' 16 102 90 26))
    $script:txtPrefix = New-Object System.Windows.Forms.TextBox
    $script:txtPrefix.Location = New-Object System.Drawing.Point(110, 100)
    $script:txtPrefix.Size = New-Object System.Drawing.Size(120, 26)
    $script:txtPrefix.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $script:txtPrefix.Text = $script:Config.prefix
    $form.Controls.Add($script:txtPrefix)
    $form.Controls.Add((New-FormLabel '示例: shot_0001.png' 240 102 200 26 $true))

    # --- 图片格式 + JPG 质量 ---
    $form.Controls.Add((New-FormLabel '图片格式:' 16 134 90 26))
    $script:comboFormat = New-Object System.Windows.Forms.ComboBox
    $script:comboFormat.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:comboFormat.Location = New-Object System.Drawing.Point(110, 132)
    $script:comboFormat.Size = New-Object System.Drawing.Size(80, 26)
    $script:comboFormat.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    [void]$script:comboFormat.Items.Add('PNG')
    [void]$script:comboFormat.Items.Add('JPG')
    $script:comboFormat.SelectedItem = if ($script:Config.format -ieq 'jpg') { 'JPG' } else { 'PNG' }
    $form.Controls.Add($script:comboFormat)
    $form.Controls.Add((New-FormLabel 'JPG 质量:' 210 134 70 26))
    $script:trackQuality = New-Object System.Windows.Forms.TrackBar
    $script:trackQuality.Minimum = 10; $script:trackQuality.Maximum = 100
    $script:trackQuality.SmallChange = 5; $script:trackQuality.LargeChange = 10
    $script:trackQuality.TickFrequency = 10
    $script:trackQuality.Location = New-Object System.Drawing.Point(280, 136)
    $script:trackQuality.Size = New-Object System.Drawing.Size(150, 24)
    $v = [int]$script:Config.jpgQuality; if ($v -lt 10) { $v = 10 }; if ($v -gt 100) { $v = 100 }
    $script:trackQuality.Value = $v
    $form.Controls.Add($script:trackQuality)
    $script:lblQualityVal = New-FormLabel "$($script:trackQuality.Value)%" 438 134 50 26
    $form.Controls.Add($script:lblQualityVal)
    $script:trackQuality.Add_Scroll({
        param($s, $e)
        $script:lblQualityVal.Text = "$($s.Value)%"
    })
    $script:comboFormat.Add_SelectedIndexChanged({
        $isJpg = ($script:comboFormat.SelectedItem.ToString() -ieq 'JPG')
        $script:trackQuality.Enabled = $script:chkSaveFile.Checked -and $isJpg
        $script:lblQualityVal.Enabled = $script:trackQuality.Enabled
    })

    # --- 番号补零位数 ---
    $form.Controls.Add((New-FormLabel '番号补零位数:' 16 166 90 26))
    $script:numPad = New-Object System.Windows.Forms.NumericUpDown
    $script:numPad.Location = New-Object System.Drawing.Point(110, 164)
    $script:numPad.Size = New-Object System.Drawing.Size(60, 26)
    $script:numPad.Minimum = 1; $script:numPad.Maximum = 6
    $script:numPad.Value = [int]$script:Config.padWidth
    $script:numPad.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $form.Controls.Add($script:numPad)
    $form.Controls.Add((New-FormLabel '补零位数 1-6（4 → 0001）' 180 166 220 26 $true))

    # --- 全屏 / 窗口热键 ---
    $script:HotkeyBoxes = @{ fullScreen = $null; window = $null }
    $form.Controls.Add((New-FormLabel '全屏热键:' 16 198 90 26))
    $script:HotkeyBoxes.fullScreen = New-HotkeyBox ($script:Config.hotkeys.fullScreen)
    $script:HotkeyBoxes.fullScreen.Location = New-Object System.Drawing.Point(110, 196)
    $script:HotkeyBoxes.fullScreen.Size = New-Object System.Drawing.Size(200, 26)
    $form.Controls.Add($script:HotkeyBoxes.fullScreen)
    $form.Controls.Add((New-FormLabel '窗口热键:' 16 228 90 26))
    $script:HotkeyBoxes.window = New-HotkeyBox ($script:Config.hotkeys.window)
    $script:HotkeyBoxes.window.Location = New-Object System.Drawing.Point(110, 226)
    $script:HotkeyBoxes.window.Size = New-Object System.Drawing.Size(200, 26)
    $form.Controls.Add($script:HotkeyBoxes.window)
    $form.Controls.Add((New-FormLabel '（单击输入框后按下组合键；退格清空=禁用）' 320 200 230 50 $true))

    # --- 区域列表 ---
    $form.Controls.Add((New-FormLabel '固定区域（可多个，各自绑定热键）:' 16 258 430 26))
    $script:listRegions = New-Object System.Windows.Forms.ListBox
    $script:listRegions.Location = New-Object System.Drawing.Point(16, 286)
    $script:listRegions.Size = New-Object System.Drawing.Size(300, 130)
    $script:listRegions.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $script:listRegions.Add_SelectedIndexChanged({ Load-RegionFields $script:listRegions.SelectedIndex })
    $form.Controls.Add($script:listRegions)
    $btnAddRegion = New-Object System.Windows.Forms.Button
    $btnAddRegion.Text = '添加区域'
    $btnAddRegion.Location = New-Object System.Drawing.Point(330, 286)
    $btnAddRegion.Size = New-Object System.Drawing.Size(90, 28)
    $btnAddRegion.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $btnAddRegion.Add_Click({
        $n = @($script:editRegions).Count + 1
        $script:editRegions = @($script:editRegions) + @([pscustomobject]@{
            name = "区域$n"; x1 = 0; y1 = 0; x2 = 200; y2 = 200; hotkey = ''
        })
        Refresh-RegionList
        $script:listRegions.SelectedIndex = $script:listRegions.Items.Count - 1
    })
    $form.Controls.Add($btnAddRegion)
    $btnDelRegion = New-Object System.Windows.Forms.Button
    $btnDelRegion.Text = '删除选中'
    $btnDelRegion.Location = New-Object System.Drawing.Point(330, 320)
    $btnDelRegion.Size = New-Object System.Drawing.Size(90, 28)
    $btnDelRegion.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $btnDelRegion.Add_Click({
        if ($script:listRegions.SelectedIndex -ge 0) {
            $list = New-Object System.Collections.ArrayList
            foreach ($r in @($script:editRegions)) { $list.Add($r) | Out-Null }
            $list.RemoveAt($script:listRegions.SelectedIndex)
            $script:editRegions = @($list.ToArray())
            Refresh-RegionList
        }
    })
    $form.Controls.Add($btnDelRegion)

    # --- 选中区域编辑 ---
    $form.Controls.Add((New-FormLabel '名称:' 16 430 50 26))
    $script:txtRegionName = New-Object System.Windows.Forms.TextBox
    $script:txtRegionName.Location = New-Object System.Drawing.Point(70, 428)
    $script:txtRegionName.Size = New-Object System.Drawing.Size(120, 26)
    $script:txtRegionName.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $form.Controls.Add($script:txtRegionName)
    $form.Controls.Add((New-FormLabel '区域热键:' 210 430 70 26))
    $script:boxRegionHotkey = New-HotkeyBox ''
    $script:boxRegionHotkey.Location = New-Object System.Drawing.Point(280, 428)
    $script:boxRegionHotkey.Size = New-Object System.Drawing.Size(200, 26)
    $form.Controls.Add($script:boxRegionHotkey)

    $form.Controls.Add((New-FormLabel '左上角:' 16 460 60 26))
    $script:numX1 = New-Object System.Windows.Forms.NumericUpDown
    $script:numY1 = New-Object System.Windows.Forms.NumericUpDown
    $script:numX1.Location = New-Object System.Drawing.Point(80, 458)
    $script:numX1.Size = New-Object System.Drawing.Size(60, 26)
    $script:numX1.Minimum = -20000; $script:numX1.Maximum = 20000
    $script:numY1.Location = New-Object System.Drawing.Point(150, 458)
    $script:numY1.Size = New-Object System.Drawing.Size(60, 26)
    $script:numY1.Minimum = 