param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $InputPath,

    [ValidateSet("CompressToPdf", "ConvertToPdf", "DeepPdf")]
    [string] $Mode = "CompressToPdf",

    [switch] $Pdf,

    [switch] $Deep
)

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "lib-common.ps1")

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# 兼容旧调用方式（-Pdf / -Deep）
if ($Deep) {
    $Mode = "DeepPdf"
} elseif ($Pdf -and $Mode -eq "CompressToPdf") {
    $Mode = "CompressToPdf"
}

function Read-LatestProgress {
    param([string] $Path)

    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    try {
        $line = Get-Content -LiteralPath $Path -Tail 1 -Encoding UTF8 -ErrorAction Stop
        if ($line) { return ($line | ConvertFrom-Json) }
    } catch {
        # 后台进程可能正并发写入，下一次轮询再读取
    }
    return $null
}

function New-UiLabel {
    param(
        [string] $Text,
        [System.Drawing.Point] $Location,
        [System.Drawing.Size] $Size,
        [System.Drawing.Font] $Font,
        [System.Drawing.Color] $Color
    )

    $label = New-Object System.Windows.Forms.Label
    $label.Text = $Text
    $label.Location = $Location
    $label.Size = $Size
    $label.Font = $Font
    $label.ForeColor = $Color
    $label.AutoEllipsis = $true
    return $label
}

$uiConfig = switch ($Mode) {
    "ConvertToPdf" {
        @{
            FormTitle      = "转为 PDF"
            Badge          = "PDF"
            RunningTitle   = "正在转换为 PDF"
            RunningSub     = "正在调用 Office/WPS 导出标准 PDF，不干扰已打开窗口"
            SuccessTitle   = "转换完成"
            SuccessSub     = "已生成 PDF 文件，原文件保持不变"
            PartialTitle   = "转换完成（有失败项）"
            FailTitle      = "转换失败"
            BackendScript  = (Join-Path $PSScriptRoot "convert-to-pdf.ps1")
            ExtraArgs      = @()
        }
    }
    "DeepPdf" {
        @{
            FormTitle      = "深度压缩 PDF"
            Badge          = "DEEP"
            RunningTitle   = "正在进行深度 PDF 压缩"
            RunningSub     = "正在安全重编码图片并优化 PDF 体积"
            SuccessTitle   = "深度压缩完成"
            SuccessSub     = "已生成更小的 PDF 副本，原文件保持不变"
            PartialTitle   = "深度压缩完成（有失败项）"
            FailTitle      = "深度压缩失败"
            BackendScript  = (Join-Path $PSScriptRoot "compress-pdf.ps1")
            ExtraArgs      = @("-Deep")
        }
    }
    default {
        @{
            FormTitle      = "压缩为 PDF"
            Badge          = "PDF"
            RunningTitle   = "正在压缩为 PDF"
            RunningSub     = "正在处理文件并生成更小体积的 PDF 副本"
            SuccessTitle   = "压缩为 PDF 完成"
            SuccessSub     = "已生成压缩 PDF 文件，原文件保持不变"
            PartialTitle   = "处理完成（有失败项）"
            FailTitle      = "处理失败"
            BackendScript  = (Join-Path $PSScriptRoot "compress-to-pdf.ps1")
            ExtraArgs      = @()
        }
    }
}

$runId = [guid]::NewGuid().ToString("N")
$progressFile = Join-Path $env:TEMP "ctx-progress-$runId.jsonl"
$resultFile = Join-Path $env:TEMP "ctx-result-$runId.json"
$stdoutFile = Join-Path $env:TEMP "ctx-stdout-$runId.txt"
$stderrFile = Join-Path $env:TEMP "ctx-stderr-$runId.txt"

$arguments = @(
    "-NoLogo", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden",
    "-File", $uiConfig.BackendScript,
    "-InputPath"
) + $InputPath + @(
    "-ProgressFile", $progressFile,
    "-ResultFile", $resultFile,
    "-Quiet"
) + $uiConfig.ExtraArgs

$argumentText = ($arguments | ForEach-Object { Quote-ProcessArgument ([string] $_) }) -join " "
$process = $null
$firstOutputPath = $null

try {
    $powershell = (Get-Command powershell.exe -ErrorAction Stop).Source
    $process = Start-Process -FilePath $powershell -ArgumentList $argumentText -WorkingDirectory $PSScriptRoot -RedirectStandardOutput $stdoutFile -RedirectStandardError $stderrFile -WindowStyle Hidden -PassThru

    [System.Windows.Forms.Application]::EnableVisualStyles()
    $form = New-Object System.Windows.Forms.Form
    $form.Text = $uiConfig.FormTitle
    $form.StartPosition = "CenterScreen"
    $form.ClientSize = New-Object System.Drawing.Size(620, 322)
    $form.FormBorderStyle = "FixedDialog"
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.ShowInTaskbar = $true
    $form.TopMost = $true
    $form.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#F5F7FB")

    $navy = [System.Drawing.ColorTranslator]::FromHtml("#173B6C")
    $blue = [System.Drawing.ColorTranslator]::FromHtml("#2563EB")
    $green = [System.Drawing.ColorTranslator]::FromHtml("#16A34A")
    $red = [System.Drawing.ColorTranslator]::FromHtml("#DC2626")
    $muted = [System.Drawing.ColorTranslator]::FromHtml("#5B6B82")

    $header = New-Object System.Windows.Forms.Panel
    $header.Location = New-Object System.Drawing.Point(0, 0)
    $header.Size = New-Object System.Drawing.Size(620, 78)
    $header.BackColor = $navy

    $badge = New-UiLabel $uiConfig.Badge (New-Object System.Drawing.Point(28, 22)) (New-Object System.Drawing.Size(58, 32)) (New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)) ([System.Drawing.Color]::White)
    $badge.TextAlign = "MiddleCenter"
    $badge.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#3B82F6")

    $title = New-UiLabel $uiConfig.RunningTitle (New-Object System.Drawing.Point(105, 15)) (New-Object System.Drawing.Size(485, 28)) (New-Object System.Drawing.Font("Microsoft YaHei UI", 12, [System.Drawing.FontStyle]::Bold)) ([System.Drawing.Color]::White)
    $subtitle = New-UiLabel $uiConfig.RunningSub (New-Object System.Drawing.Point(106, 45)) (New-Object System.Drawing.Size(485, 22)) (New-Object System.Drawing.Font("Microsoft YaHei UI", 9)) ([System.Drawing.ColorTranslator]::FromHtml("#D6E5FA"))
    $header.Controls.AddRange(@($badge, $title, $subtitle))

    $fileName = [string]::Join("、", @($InputPath | ForEach-Object { [System.IO.Path]::GetFileName([string] $_) }))
    $fileLabel = New-UiLabel $fileName (New-Object System.Drawing.Point(28, 94)) (New-Object System.Drawing.Size(564, 24)) (New-Object System.Drawing.Font("Microsoft YaHei UI", 9, [System.Drawing.FontStyle]::Bold)) $navy

    $status = New-UiLabel "正在启动处理引擎..." (New-Object System.Drawing.Point(28, 122)) (New-Object System.Drawing.Size(500, 22)) (New-Object System.Drawing.Font("Microsoft YaHei UI", 9)) $muted

    $progressTrack = New-Object System.Windows.Forms.Panel
    $progressTrack.Location = New-Object System.Drawing.Point(28, 153)
    $progressTrack.Size = New-Object System.Drawing.Size(492, 14)
    $progressTrack.BackColor = [System.Drawing.ColorTranslator]::FromHtml("#DCE7F6")

    $progressFill = New-Object System.Windows.Forms.Panel
    $progressFill.Location = New-Object System.Drawing.Point(0, 0)
    $progressFill.Size = New-Object System.Drawing.Size(2, 14)
    $progressFill.BackColor = $blue
    $progressTrack.Controls.Add($progressFill)

    $percent = New-UiLabel "0%" (New-Object System.Drawing.Point(525, 145)) (New-Object System.Drawing.Size(80, 30)) (New-Object System.Drawing.Font("Segoe UI", 15, [System.Drawing.FontStyle]::Bold)) $blue
    $percent.TextAlign = "MiddleRight"
    $percent.AutoEllipsis = $false

    $detailPanel = New-Object System.Windows.Forms.Panel
    $detailPanel.Location = New-Object System.Drawing.Point(28, 188)
    $detailPanel.Size = New-Object System.Drawing.Size(564, 66)
    $detailPanel.BackColor = [System.Drawing.Color]::White
    $detailPanel.BorderStyle = "FixedSingle"

    $detailLabel = New-UiLabel "处理完成后，这里会显示输出文件与结果摘要。" (New-Object System.Drawing.Point(10, 7)) (New-Object System.Drawing.Size(542, 52)) (New-Object System.Drawing.Font("Microsoft YaHei UI", 9)) $muted
    $detailLabel.AutoEllipsis = $false
    $detailLabel.AutoSize = $false
    $detailPanel.Controls.Add($detailLabel)

    $locateBtn = New-Object System.Windows.Forms.Button
    $locateBtn.Location = New-Object System.Drawing.Point(348, 271)
    $locateBtn.Size = New-Object System.Drawing.Size(124, 32)
    $locateBtn.Text = "定位输出文件"
    $locateBtn.Visible = $false
    $locateBtn.FlatStyle = "Flat"
    $locateBtn.FlatAppearance.BorderColor = $blue
    $locateBtn.BackColor = [System.Drawing.Color]::White
    $locateBtn.ForeColor = $blue
    $locateBtn.Font = New-Object System.Drawing.Font("Microsoft YaHei UI", 9)
    $locateBtn.Add_Click({
        if ($script:firstOutputPath -and (Test-Path -LiteralPath $script:firstOutputPath)) {
            Start-Process explorer.exe -ArgumentList "/select,`"$($script:firstOutputPath)`""
        }
    })

    $close = New-Object System.Windows.Forms.Button
    $close.Location = New-Object System.Drawing.Point(482, 271)
    $close.Size = New-Object System.Drawing.Size(110, 32)
    $close.Text = "关闭"
    $close.Enabled = $false
    $close.FlatStyle = "Flat"
    $close.FlatAppearance.BorderSize = 0
    $close.BackColor = $blue
    $close.ForeColor = [System.Drawing.Color]::White
    $close.Font = New-Object System.Drawing.Font("Microsoft YaHei UI", 9, [System.Drawing.FontStyle]::Bold)
    $close.Add_Click({ $form.Close() })

    $hint = New-UiLabel "原文件不会被覆盖" (New-Object System.Drawing.Point(28, 277)) (New-Object System.Drawing.Size(300, 24)) (New-Object System.Drawing.Font("Microsoft YaHei UI", 8)) $muted
    $form.Controls.AddRange(@($header, $fileLabel, $status, $progressTrack, $percent, $detailPanel, $hint, $locateBtn, $close))

    function Set-ProgressVisual {
        param([int] $Value, [bool] $Completed, [bool] $HasError = $false)

        $clamped = [math]::Max(0, [math]::Min(100, $Value))
        $width = [math]::Max(2, [int]($progressTrack.Width * $clamped / 100))
        $progressFill.Width = $width
        $color = if ($HasError) { $red } elseif ($Completed) { $green } else { $blue }
        $progressFill.BackColor = $color
        $percent.Text = "$clamped%"
        $percent.ForeColor = $color
    }

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 150
    $timer.Add_Tick({
        $ev = Read-LatestProgress -Path $progressFile
        if ($ev) {
            $value = [math]::Max(0, [math]::Min(100, [int] $ev.percent))
            Set-ProgressVisual -Value $value -Completed ($value -ge 100)
            if ($ev.message) { $status.Text = [string] $ev.message }
        }

        if (-not $process.HasExited) { return }
        $timer.Stop()
        $process.WaitForExit()

        $parsed = $null
        try {
            $parsed = Read-JsonResultFile -ResultFile $resultFile
            if ($null -eq $parsed -and (Test-Path -LiteralPath $stdoutFile)) {
                $raw = [System.IO.File]::ReadAllText($stdoutFile, [System.Text.Encoding]::Default).Trim()
                if ($raw) { $parsed = $raw | ConvertFrom-Json }
            }
        } catch {
            $parsed = $null
        }

        if ($null -ne $parsed) {
            $items = @($parsed)
            $messages = @($items | ForEach-Object { $_.Message } | Where-Object { $_ })
            $detailLabel.Text = ($messages -join [Environment]::NewLine)
            $failedCount = @($items | Where-Object { -not $_.Ok }).Count
            $successItem = $items | Where-Object { $_.Ok -and $_.PSObject.Properties["OutputPath"] -and $_.OutputPath } | Select-Object -First 1
            if ($successItem) {
                $script:firstOutputPath = [string] $successItem.OutputPath
                $locateBtn.Visible = $true
            }

            if ($failedCount -gt 0 -and $failedCount -eq $items.Count) {
                Set-ProgressVisual -Value 100 -Completed $true -HasError $true
                $status.Text = "处理未成功"
                $title.Text = $uiConfig.FailTitle
                $subtitle.Text = "请查看下方提示，原文件未被修改"
            } elseif ($failedCount -gt 0) {
                Set-ProgressVisual -Value 100 -Completed $true
                $status.Text = "部分文件未成功处理"
                $title.Text = $uiConfig.PartialTitle
                $subtitle.Text = "请查看下方结果摘要，原文件保持不变"
            } else {
                Set-ProgressVisual -Value 100 -Completed $true
                $status.Text = "处理完成"
                $title.Text = $uiConfig.SuccessTitle
                $subtitle.Text = $uiConfig.SuccessSub
            }
        } else {
            $errorText = "处理程序没有返回结果。"
            if (Test-Path -LiteralPath $stderrFile) {
                $stderr = [System.IO.File]::ReadAllText($stderrFile, [System.Text.Encoding]::Default).Trim()
                if ($stderr) { $errorText += [Environment]::NewLine + $stderr }
            }
            Set-ProgressVisual -Value 100 -Completed $true -HasError $true
            $status.Text = "处理失败"
            $detailLabel.Text = $errorText
            $title.Text = $uiConfig.FailTitle
            $subtitle.Text = "请查看错误信息，原文件未被修改"
        }
        $close.Enabled = $true
    })

    $form.Add_FormClosing({
        $timer.Stop()
        if ($process -and -not $process.HasExited) {
            try { $process.Kill() } catch {}
        }
    })

    $timer.Start()
    [void] $form.ShowDialog()
} finally {
    foreach ($tmp in @($progressFile, $resultFile, $stdoutFile, $stderrFile)) {
        Remove-FileQuietly $tmp
    }
}
