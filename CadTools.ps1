param([switch]$Check)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$ErrorActionPreference = 'Stop'
$script:Root = $PSScriptRoot
if (-not $script:Root) { $script:Root = Split-Path -Parent $MyInvocation.MyCommand.Path }

# ---------------- 读取片段库 ----------------
$jsonPath = Join-Path $script:Root 'snippets.json'
if (-not (Test-Path -LiteralPath $jsonPath)) {
    [System.Windows.Forms.MessageBox]::Show("找不到 snippets.json，请把它和本程序放在同一目录。", "CAD 快捷工具") | Out-Null
    exit 1
}
$script:Data = (Get-Content -LiteralPath $jsonPath -Encoding UTF8 -Raw) | ConvertFrom-Json

if ($Check) {
    $n = 0
    foreach ($c in $script:Data.categories) { $n += $c.items.Count }
    Write-Output ("OK categories=" + $script:Data.categories.Count + " items=" + $n)
    exit 0
}

# ---------------- AutoCAD 连接 ----------------
$script:Acad = $null
$script:Connected = $false

function Connect-Cad {
    param([switch]$AllowStart)
    $script:Acad = $null
    try {
        $script:Acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject('AutoCAD.Application')
    } catch {
        if ($AllowStart) {
            try { $script:Acad = New-Object -ComObject 'AutoCAD.Application' } catch { $script:Acad = $null }
        } else {
            $script:Acad = $null
        }
    }
    if ($null -ne $script:Acad) {
        try { $script:Acad.Visible = $true } catch { }
        $script:Connected = $true
        try { $name = $script:Acad.ActiveDocument.Name } catch { $name = '(无文档)' }
        return "已连接：$name"
    }
    $script:Connected = $false
    return '未连接（请先打开 AutoCAD）'
}

# ---------------- 发送代码 ----------------
function Send-Code([string]$code, [string]$mode) {
    if ($null -eq $script:Acad) { [void](Connect-Cad -AllowStart) }
    if ($null -eq $script:Acad) { throw '未连接到 AutoCAD，请先打开 CAD 后点“连接 CAD”。' }

    $cr = [string][char]13

    if ($mode -eq 'newdoc') {
        $tplName = $code.Trim()
        $path = $null
        # 1) 先找工具所在文件夹（便携包自带样板）
        $local = Join-Path $script:Root $tplName
        if (Test-Path -LiteralPath $local) { $path = $local }
        # 2) 桌面
        if ($null -eq $path) {
            $hit2 = Get-ChildItem -LiteralPath (Join-Path $env:USERPROFILE 'Desktop') -Filter $tplName -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($null -ne $hit2) { $path = $hit2.FullName }
        }
        # 3) AutoCAD 模板目录（所有版本）
        if ($null -eq $path) {
            $base = Join-Path $env:LOCALAPPDATA 'Autodesk'
            if (Test-Path -LiteralPath $base) {
                $hit = Get-ChildItem -LiteralPath $base -Recurse -Filter $tplName -ErrorAction SilentlyContinue | Select-Object -First 1
                if ($null -ne $hit) { $path = $hit.FullName }
            }
        }
        if ($null -eq $path) { throw ('找不到模板文件 ' + $tplName + '，请把样板放到工具文件夹或安装到 AutoCAD 模板目录。') }
        [void]$script:Acad.Documents.Add($path)
        return
    }

    if ($mode -eq 'installtpl') {
        $pattern = $code.Trim()
        if ($pattern.Length -eq 0) { $pattern = '*.dwt' }
        $files = @(Get-ChildItem -LiteralPath $script:Root -Filter $pattern -ErrorAction SilentlyContinue)
        if ($files.Count -eq 0) { throw ('工具文件夹里没有匹配 ' + $pattern + ' 的样板文件。') }
        $base = Join-Path $env:LOCALAPPDATA 'Autodesk'
        if (-not (Test-Path -LiteralPath $base)) { throw '找不到 AutoCAD 的用户数据目录。' }
        $dirs = @(Get-ChildItem -LiteralPath $base -Recurse -Directory -Filter 'Template' -Depth 5 -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq 'Template' -and $_.FullName -match 'AutoCAD' })
        if ($dirs.Count -eq 0) { throw '没有找到 AutoCAD 的 Template 目录，请先运行一次 AutoCAD。' }
        $installed = 0
        foreach ($d in $dirs) {
            foreach ($f in $files) {
                try {
                    Copy-Item -LiteralPath $f.FullName -Destination (Join-Path $d.FullName $f.Name) -Force
                    $installed++
                } catch { }
            }
        }
        if ($installed -eq 0) { throw '样板复制失败（可能没有写入权限）。' }
        return
    }

    $doc = $script:Acad.ActiveDocument

    if ($mode -eq 'lisp') {
        $one = ($code -replace "\r?\n", ' ').Trim()
        if ($one.Length -gt 1900) {
            throw ('这段代码有 ' + $one.Length + ' 个字符，超过 AutoCAD 单次命令上限（约 2048 字符），会被截断卡死。请把这段拆成两次发送。')
        }
        $doc.SendCommand($one + $cr)
    } else {
        $sb = New-Object System.Text.StringBuilder
        foreach ($ln in ($code -split "\r?\n")) {
            $t = $ln.Trim()
            if ($t.Length -gt 0) { [void]$sb.Append($t + $cr) }
        }
        $doc.SendCommand($sb.ToString())
    }
}

# ---------------- 自定义粗糙度代码生成 ----------------
$script:RoughTemplate = @'
(progn (vl-load-com) (if (not (tblsearch "LAYER" "细线层")) (entmake (list (cons 0 "LAYER") (cons 2 "细线层") (cons 70 0) (cons 62 4) (cons 6 "Continuous")))) (if (not (tblsearch "STYLE" "CCDSYM")) (entmake (list (cons 0 "STYLE") (cons 100 "AcDbSymbolTableRecord") (cons 100 "AcDbTextStyleTableRecord") (cons 2 "CCDSYM") (cons 70 0) (cons 40 0.0) (cons 41 0.7) (cons 50 0.0) (cons 71 0) (cons 42 2.5) (cons 3 "txt.shx") (cons 4 "")))) (setq sty (if (tblsearch "STYLE" "CCDSYM") "CCDSYM" (getvar "TEXTSTYLE"))) (setq ra "@RA@") (setq bn (cond ((= ra "1.6") "CCD16S") ((= ra "3.2") "CCD32S") ((= ra "6.3") "CCD63S") ((= ra "12.5") "CCD125S") (T (strcat "CCD" (vl-string-translate ".,-" "___" ra) "S")))) (if (not (tblsearch "BLOCK" bn)) (progn (entmake (list (cons 0 "BLOCK") (cons 2 bn) (cons 70 0) (cons 10 (list 0.0 0.0 0.0)))) (entmake (list (cons 0 "LINE") (cons 8 "细线层") (cons 10 (list 0.0 0.0 0.0)) (cons 11 (list -2.9495 5.0 0.0)))) (entmake (list (cons 0 "LINE") (cons 8 "细线层") (cons 10 (list 2.9495 5.0 0.0)) (cons 11 (list -2.9495 5.0 0.0)))) (entmake (list (cons 0 "LINE") (cons 8 "细线层") (cons 10 (list 0.0 0.0 0.0)) (cons 11 (list 5.8989 10.0 0.0)))) (entmake (list (cons 0 "LINE") (cons 8 "细线层") (cons 10 (list 5.8989 10.0 0.0)) (cons 11 (list 12.4088 10.0 0.0)))) (entmake (list (cons 0 "TEXT") (cons 8 "细线层") (cons 10 (list 4.2 1.0 0.0)) (cons 40 3.5) (cons 7 sty) (cons 1 (strcat "Ra" ra)))) (entmake (list (cons 0 "ENDBLK"))))) (setq p (getpoint "\n指定被测表面点: ")) (if p (command "_.INSERT" bn p 1 1 0)) (princ))
'@

function New-RoughCode([string]$ra) {
    return $script:RoughTemplate.Replace('@RA@', $ra)
}

# ---------------- 界面 ----------------
[System.Windows.Forms.Application]::EnableVisualStyles()
[System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false)

$fontUI = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
$fontBtn = New-Object System.Drawing.Font('Microsoft YaHei UI', 9.5)
$fontCode = New-Object System.Drawing.Font('Consolas', 9.5)

$form = New-Object System.Windows.Forms.Form
$form.Text = 'CAD 快捷工具  v2.0'
$form.ClientSize = New-Object System.Drawing.Size(1020, 720)
$form.StartPosition = 'CenterScreen'
$form.Font = $fontUI
$form.MinimumSize = New-Object System.Drawing.Size(860, 600)
$form.BackColor = [System.Drawing.Color]::FromArgb(246, 247, 250)

# 顶部工具条
$top = New-Object System.Windows.Forms.Panel
$top.Dock = 'Top'
$top.Height = 52
$top.Padding = New-Object System.Windows.Forms.Padding(10, 9, 10, 9)
$top.BackColor = [System.Drawing.Color]::White

$lblSearch = New-Object System.Windows.Forms.Label
$lblSearch.Text = '搜索：'
$lblSearch.AutoSize = $true
$lblSearch.Location = New-Object System.Drawing.Point(12, 16)
$top.Controls.Add($lblSearch)

$txtSearch = New-Object System.Windows.Forms.TextBox
$txtSearch.Location = New-Object System.Drawing.Point(58, 13)
$txtSearch.Size = New-Object System.Drawing.Size(230, 26)
$top.Controls.Add($txtSearch)

$chkAuto = New-Object System.Windows.Forms.CheckBox
$chkAuto.Text = '点击按钮立即发送到 CAD'
$chkAuto.AutoSize = $true
$chkAuto.Location = New-Object System.Drawing.Point(304, 15)
$chkAuto.Checked = $true
$top.Controls.Add($chkAuto)

$btnConnect = New-Object System.Windows.Forms.Button
$btnConnect.Text = '连接 CAD'
$btnConnect.Size = New-Object System.Drawing.Size(92, 28)
$btnConnect.Location = New-Object System.Drawing.Point(540, 12)
$btnConnect.FlatStyle = 'Flat'
$top.Controls.Add($btnConnect)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = '未连接（请先打开 AutoCAD）'
$lblStatus.AutoSize = $true
$lblStatus.Location = New-Object System.Drawing.Point(644, 17)
$lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(120, 120, 120)
$top.Controls.Add($lblStatus)

$form.Controls.Add($top)

# 底部：代码预览 + 操作
$bottom = New-Object System.Windows.Forms.Panel
$bottom.Dock = 'Bottom'
$bottom.Height = 210
$bottom.Padding = New-Object System.Windows.Forms.Padding(10, 6, 10, 10)
$bottom.BackColor = [System.Drawing.Color]::White

$lblCode = New-Object System.Windows.Forms.Label
$lblCode.Text = '命令 / 代码预览（可编辑，改完再发送）'
$lblCode.Dock = 'Top'
$lblCode.Height = 22
$lblCode.ForeColor = [System.Drawing.Color]::FromArgb(70, 70, 70)
$bottom.Controls.Add($lblCode)

$right = New-Object System.Windows.Forms.Panel
$right.Dock = 'Right'
$right.Width = 132
$right.Padding = New-Object System.Windows.Forms.Padding(6, 4, 0, 0)
$bottom.Controls.Add($right)

$btnSend = New-Object System.Windows.Forms.Button
$btnSend.Text = '发送到 CAD'
$btnSend.Size = New-Object System.Drawing.Size(120, 40)
$btnSend.Location = New-Object System.Drawing.Point(6, 6)
$btnSend.BackColor = [System.Drawing.Color]::FromArgb(30, 120, 220)
$btnSend.ForeColor = [System.Drawing.Color]::White
$btnSend.FlatStyle = 'Flat'
$btnSend.Font = $fontBtn
$right.Controls.Add($btnSend)

$btnCopy = New-Object System.Windows.Forms.Button
$btnCopy.Text = '复制代码'
$btnCopy.Size = New-Object System.Drawing.Size(120, 34)
$btnCopy.Location = New-Object System.Drawing.Point(6, 54)
$btnCopy.FlatStyle = 'Flat'
$right.Controls.Add($btnCopy)

$btnClear = New-Object System.Windows.Forms.Button
$btnClear.Text = '清空'
$btnClear.Size = New-Object System.Drawing.Size(120, 30)
$btnClear.Location = New-Object System.Drawing.Point(6, 94)
$btnClear.FlatStyle = 'Flat'
$right.Controls.Add($btnClear)

$txtCode = New-Object System.Windows.Forms.TextBox
$txtCode.Dock = 'Fill'
$txtCode.Multiline = $true
$txtCode.ScrollBars = 'Both'
$txtCode.WordWrap = $false
$txtCode.Font = $fontCode
$txtCode.BackColor = [System.Drawing.Color]::FromArgb(252, 252, 250)
$bottom.Controls.Add($txtCode)
$txtCode.BringToFront()

$form.Controls.Add($bottom)

# 分类页签
$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Dock = 'Fill'
$tabs.Font = $fontUI
$form.Controls.Add($tabs)
$tabs.BringToFront()

$tip = New-Object System.Windows.Forms.ToolTip
$tip.AutoPopDelay = 12000
$tip.InitialDelay = 300
$tip.ReshowDelay = 100

$script:AllButtons = New-Object System.Collections.ArrayList
$script:CurrentCode = ''
$script:CurrentMode = 'lisp'

foreach ($cat in $script:Data.categories) {
    $page = New-Object System.Windows.Forms.TabPage
    $page.Text = [string]$cat.name
    $page.BackColor = [System.Drawing.Color]::FromArgb(246, 247, 250)
    $flow = New-Object System.Windows.Forms.FlowLayoutPanel
    $flow.Dock = 'Fill'
    $flow.Padding = New-Object System.Windows.Forms.Padding(10)
    $flow.AutoScroll = $true
    $flow.WrapContents = $true
    $page.Controls.Add($flow)

    foreach ($it in $cat.items) {
        $b = New-Object System.Windows.Forms.Button
        $b.Text = [string]$it.name
        $b.Size = New-Object System.Drawing.Size(228, 58)
        $b.Margin = New-Object System.Windows.Forms.Padding(6)
        $b.FlatStyle = 'Flat'
        $b.TextAlign = 'MiddleLeft'
        $b.Padding = New-Object System.Windows.Forms.Padding(10, 0, 6, 0)
        $b.BackColor = [System.Drawing.Color]::White
        $b.Font = $fontBtn
        $tip.SetToolTip($b, [string]$it.desc)
        $b.Tag = $it
        [void]$script:AllButtons.Add($b)

        $b.Add_Click({
            param($sender, $e)
            $item = $sender.Tag
            $script:CurrentCode = [string]$item.code
            $script:CurrentMode = [string]$item.mode
            $txtCode.Text = $script:CurrentCode
            if ($chkAuto.Checked) {
                $lblStatus.Text = '已发送「' + [string]$item.name + '」，请在 AutoCAD 中完成操作…'
                $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(30, 120, 220)
                [System.Windows.Forms.Application]::DoEvents()
                try {
                    Send-Code $script:CurrentCode $script:CurrentMode
                    $lblStatus.Text = '完成：' + [string]$item.name
                    $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(20, 140, 60)
                } catch {
                    $lblStatus.Text = '发送失败：' + $_.Exception.Message
                    $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(190, 40, 40)
                }
            } else {
                $lblStatus.Text = '已生成代码：' + [string]$item.name
                $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(70, 70, 70)
            }
        })
        $flow.Controls.Add($b)
    }

    # 粗糙度页签：自定义 Ra 输入框
    if ([string]$cat.name -eq '粗糙度符号') {
        $pRa = New-Object System.Windows.Forms.Panel
        $pRa.Size = New-Object System.Drawing.Size(760, 82)
        $pRa.Margin = New-Object System.Windows.Forms.Padding(6)
        $pRa.BackColor = [System.Drawing.Color]::FromArgb(236, 244, 255)
        $pRa.BorderStyle = 'FixedSingle'

        $lblRa = New-Object System.Windows.Forms.Label
        $lblRa.Text = '自定义 Ra 值：'
        $lblRa.AutoSize = $true
        $lblRa.Location = New-Object System.Drawing.Point(10, 12)
        $pRa.Controls.Add($lblRa)

        $tbRa = New-Object System.Windows.Forms.TextBox
        $tbRa.Location = New-Object System.Drawing.Point(98, 9)
        $tbRa.Size = New-Object System.Drawing.Size(84, 24)
        $tbRa.Text = '3.2'
        $pRa.Controls.Add($tbRa)

        $bRa = New-Object System.Windows.Forms.Button
        $bRa.Text = '插入自定义粗糙度符号'
        $bRa.Size = New-Object System.Drawing.Size(170, 28)
        $bRa.Location = New-Object System.Drawing.Point(196, 7)
        $bRa.FlatStyle = 'Flat'
        $bRa.BackColor = [System.Drawing.Color]::White
        $pRa.Controls.Add($bRa)

        $lblRaTip = New-Object System.Windows.Forms.Label
        $lblRaTip.Text = '输入任意数值（如 0.8 / 1.6 / 3.2 / 6.3 / 12.5），点按钮后在 CAD 里点被测表面。'
        $lblRaTip.AutoSize = $true
        $lblRaTip.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
        $lblRaTip.Location = New-Object System.Drawing.Point(10, 48)
        $pRa.Controls.Add($lblRaTip)

        $bRa.Add_Click({
            $val = $tbRa.Text.Trim().Replace(',', '.')
            $val = $val -replace '^[Rr][Aa]\s*', ''
            if ($val -notmatch '^\d+(\.\d+)?$') {
                [System.Windows.Forms.MessageBox]::Show('请输入数字形式的 Ra 值，例如 3.2（可写 Ra3.2 或 3,2）', 'CAD 快捷工具') | Out-Null
                return
            }
            $code = New-RoughCode $val
            $script:CurrentCode = $code
            $script:CurrentMode = 'lisp'
            $txtCode.Text = $code
            if ($chkAuto.Checked) {
                $lblStatus.Text = '已发送自定义 Ra ' + $val + '，请在 AutoCAD 里点被测表面…'
                $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(30, 120, 220)
                [System.Windows.Forms.Application]::DoEvents()
                try {
                    Send-Code $code 'lisp'
                    $lblStatus.Text = '完成：自定义 Ra ' + $val
                    $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(20, 140, 60)
                } catch {
                    $lblStatus.Text = '发送失败：' + $_.Exception.Message
                    $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(190, 40, 40)
                }
            } else {
                $lblStatus.Text = '已生成代码：自定义 Ra ' + $val
                $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(70, 70, 70)
            }
        })

        $flow.Controls.Add($pRa)
    }

    $tabs.TabPages.Add($page)
}

# 事件
$btnConnect.Add_Click({
    $msg = Connect-Cad -AllowStart
    $lblStatus.Text = $msg
    if ($script:Connected) { $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(20, 140, 60) }
    else { $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(190, 40, 40) }
})

$btnSend.Add_Click({
    $lblStatus.Text = '已发送，请在 AutoCAD 中完成操作…'
    $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(30, 120, 220)
    [System.Windows.Forms.Application]::DoEvents()
    try {
        Send-Code $txtCode.Text $script:CurrentMode
        $lblStatus.Text = '已发送到 AutoCAD 命令行'
        $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(20, 140, 60)
    } catch {
        $lblStatus.Text = '发送失败：' + $_.Exception.Message
        $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(190, 40, 40)
    }
})

$btnCopy.Add_Click({
    if ($txtCode.Text.Length -gt 0) {
        [System.Windows.Forms.Clipboard]::SetText($txtCode.Text)
        $lblStatus.Text = '代码已复制，可在 CAD 命令行 Ctrl+V 粘贴'
        $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(20, 140, 60)
    }
})

$btnClear.Add_Click({ $txtCode.Text = '' })

$txtSearch.Add_TextChanged({
    $kw = $txtSearch.Text.Trim().ToLower()
    foreach ($b in $script:AllButtons) {
        $item = $b.Tag
        $hay = ([string]$item.name + ' ' + [string]$item.desc).ToLower()
        if ($kw.Length -eq 0 -or $hay.Contains($kw)) { $b.Visible = $true } else { $b.Visible = $false }
    }
})

$form.Add_Shown({
    [void](Connect-Cad)
    if ($script:Connected) {
        $lblStatus.Text = '已连接 AutoCAD，点击左侧功能即可使用'
        $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(20, 140, 60)
    } else {
        $lblStatus.Text = '未连接：请先打开 AutoCAD，再点右上角「连接 CAD」'
        $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(190, 40, 40)
    }
})

[void]$form.ShowDialog()