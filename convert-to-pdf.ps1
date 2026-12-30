param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $InputPath,

    [ValidateSet("Print", "Screen")]
    [string] $Mode = "Print",

    [string] $OutputPath,

    [switch] $Quiet,

    [switch] $Json,

    [string] $ProgressFile,

    [string] $ResultFile
)

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "lib-common.ps1")

# 交互模式（直接右键「转为 PDF」触发）自动弹出统一进度窗口
if (-not $Json -and -not $Quiet -and -not $ProgressFile -and -not $ResultFile -and -not $OutputPath) {
    $progressUi = Join-Path $PSScriptRoot "compress-progress.ps1"
    $uiArgs = @("-NoLogo", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-File", $progressUi, "-Mode", "ConvertToPdf", "-InputPath") + $InputPath
    & powershell.exe @uiArgs
    exit $LASTEXITCODE
}

if ($OutputPath -and $InputPath.Count -gt 1) {
    throw "指定 -OutputPath 时一次只能转换单个文件。"
}

function Get-RunningProcessIds {
    param([string[]] $ProcessNames)

    $ids = New-Object System.Collections.Generic.HashSet[int]
    foreach ($procName in $ProcessNames) {
        $procs = Get-Process -Name $procName -ErrorAction SilentlyContinue
        foreach ($p in $procs) {
            [void] $ids.Add($p.Id)
        }
    }
    return $ids
}

function Test-HasNewProcess {
    param(
        [System.Collections.Generic.HashSet[int]] $BeforeIds,
        [string[]] $ProcessNames
    )

    foreach ($procName in $ProcessNames) {
        $procs = Get-Process -Name $procName -ErrorAction SilentlyContinue
        foreach ($p in $procs) {
            if (-not $BeforeIds.Contains($p.Id)) {
                return $true
            }
        }
    }
    return $false
}

function New-OfficeComApplication {
    param(
        [Parameter(Mandatory = $true)]
        [hashtable[]] $Candidates
    )

    $lastError = $null
    foreach ($candidate in $Candidates) {
        $progId = [string] $candidate.ProgId
        $processNames = [string[]] $candidate.ProcessNames
        $isWps = [bool] $candidate.IsWps
        $beforePids = Get-RunningProcessIds -ProcessNames $processNames
        $hadExisting = ($beforePids.Count -gt 0)
        try {
            $app = New-Object -ComObject $progId
            $spawnedNew = Test-HasNewProcess -BeforeIds $beforePids -ProcessNames $processNames
            Write-ToolLog -Source "convert-to-pdf" -Message "COM 启动成功：$progId (hadExisting=$hadExisting, spawnedNew=$spawnedNew)"
            return [pscustomobject]@{
                Application = $app
                ProgId      = $progId
                HadExisting = $hadExisting
                SpawnedNew  = $spawnedNew
                IsWps       = $isWps
            }
        } catch {
            $lastError = $_
            Write-ToolLog -Source "convert-to-pdf" -Level "WARN" -Message "COM 启动失败：$progId -> $($_.Exception.Message)"
        }
    }

    if ($lastError) {
        throw $lastError.Exception
    }
    throw "未找到可用的 Office 或 WPS COM 组件。"
}

function Convert-WordDocumentToPdf {
    param(
        [Parameter(Mandatory = $true)]
        [string] $SourcePath,

        [Parameter(Mandatory = $true)]
        [string] $DestinationPath,

        [ValidateSet("Print", "Screen")]
        [string] $ExportMode = "Print"
    )

    $session = $null
    $application = $null
    $documents = $null
    $document = $null
    $initialCount = 0

    try {
        $session = New-OfficeComApplication -Candidates @(
            @{ ProgId = "Word.Application"; ProcessNames = @("WINWORD"); IsWps = $false },
            @{ ProgId = "KWPS.Application"; ProcessNames = @("wps"); IsWps = $true },
            @{ ProgId = "WPS.Application";  ProcessNames = @("wps"); IsWps = $true }
        )
        $application = $session.Application
        $documents = $application.Documents
        try { $initialCount = [int] $documents.Count } catch { $initialCount = 1 }

        if ($session.SpawnedNew -and -not $session.IsWps) {
            try { $application.Visible = $false } catch {}
        }
        try { $application.DisplayAlerts = 0 } catch {}
        try { $application.AutomationSecurity = 3 } catch {}

        # 以只读、不加入最近文档方式打开临时副本，避免干扰用户原文件
        $document = $documents.Open($SourcePath, $false, $true, $false)

        # wdExportFormatPDF = 17; OptimizeFor: 0 = Print, 1 = OnScreen
        $optimizeFor = if ($ExportMode -eq "Screen") { 1 } else { 0 }
        try {
            $document.ExportAsFixedFormat($DestinationPath, 17, $false, $optimizeFor)
        } catch {
            Write-ToolLog -Source "convert-to-pdf" -Level "WARN" -Message "Word 4 参数 ExportAsFixedFormat 回退为 2 参数：$($_.Exception.Message)"
            $document.ExportAsFixedFormat($DestinationPath, 17)
        }
    } finally {
        if ($null -ne $document) {
            try { $document.Close($false) } catch {}
            Release-ComObject $document
        }

        $remainingCount = -1
        if ($null -ne $documents) {
            try { $remainingCount = [int] $documents.Count } catch { $remainingCount = -1 }
            Release-ComObject $documents
        }

        if ($null -ne $application) {
            # 严格防误关：仅当本次确由脚本新拉起进程、打开前无文档、关闭后也无任何剩余文档，且非共用 WPS 壳进程时才退出
            $canQuit = ($null -ne $session) -and $session.SpawnedNew -and ($initialCount -eq 0) -and ($remainingCount -eq 0) -and (-not ($session.IsWps -and $session.HadExisting))
            if ($canQuit) {
                Write-ToolLog -Source "convert-to-pdf" -Message "安全退出本次新建的 Word 实例：$($session.ProgId)"
                try { $application.Quit($false) } catch {}
            } else {
                Write-ToolLog -Source "convert-to-pdf" -Message "保留现有 Word/WPS 实例不退出 (initialCount=$initialCount, remaining=$remainingCount)"
            }
            Release-ComObject $application
        }
    }
}

function Convert-PresentationToPdf {
    param(
        [Parameter(Mandatory = $true)]
        [string] $SourcePath,

        [Parameter(Mandatory = $true)]
        [string] $DestinationPath,

        [ValidateSet("Print", "Screen")]
        [string] $ExportMode = "Print"
    )

    $session = $null
    $application = $null
    $presentations = $null
    $presentation = $null
    $initialCount = 0

    try {
        $session = New-OfficeComApplication -Candidates @(
            @{ ProgId = "PowerPoint.Application"; ProcessNames = @("POWERPNT"); IsWps = $false },
            @{ ProgId = "KWPP.Application";       ProcessNames = @("wpp", "wps"); IsWps = $true }
        )
        $application = $session.Application
        try { $application.AutomationSecurity = 3 } catch {}
        $presentations = $application.Presentations
        try { $initialCount = [int] $presentations.Count } catch { $initialCount = 1 }

        # 优先无窗口只读打开（msoTrue = -1, msoFalse = 0）；若个别 WPS 版本拒绝无窗口，自动降级为带窗口只读打开
        try {
            $presentation = $presentations.Open($SourcePath, -1, 0, 0)
        } catch {
            Write-ToolLog -Source "convert-to-pdf" -Level "WARN" -Message "无窗口打开演示文稿失败，回退常规只读打开：$($_.Exception.Message)"
            $presentation = $presentations.Open($SourcePath, -1, 0, -1)
        }

        # ExportAsFixedFormat 需要严格按 COM 签名或借助 InvokeMember 调用；失败时平滑回退 SaveAs(ppSaveAsPDF=32)
        $intent = if ($ExportMode -eq "Screen") { 2 } else { 1 }
        $exported = $false
        if ($ExportMode -eq "Screen") {
            try {
                $missing = [System.Type]::Missing
                $presentation.ExportAsFixedFormat(
                    $DestinationPath, 2, $intent, 0, 1, 1, 0, $missing, 1, "", $true, $true, $true, $true, $false
                )
                $exported = $true
            } catch {
                Write-ToolLog -Source "convert-to-pdf" -Level "WARN" -Message "ExportAsFixedFormat(Screen) 回退 SaveAs(32)：$($_.Exception.Message)"
            }
        }

        if (-not $exported) {
            $presentation.SaveAs($DestinationPath, 32)
        }
    } finally {
        if ($null -ne $presentation) {
            try { $presentation.Close() } catch {}
            Release-ComObject $presentation
        }

        $remainingCount = -1
        if ($null -ne $presentations) {
            try { $remainingCount = [int] $presentations.Count } catch { $remainingCount = -1 }
            Release-ComObject $presentations
        }

        if ($null -ne $application) {
            # PowerPoint / WPS 演示均为单实例 COM，仅在本脚本新拉起进程且无任何已有/剩余演示文稿时才 Quit
            $canQuit = ($null -ne $session) -and $session.SpawnedNew -and (-not $session.HadExisting) -and ($initialCount -eq 0) -and ($remainingCount -eq 0)
            if ($canQuit) {
                Write-ToolLog -Source "convert-to-pdf" -Message "安全退出本次新建的演示实例：$($session.ProgId)"
                try { $application.Quit() } catch {}
            } else {
                Write-ToolLog -Source "convert-to-pdf" -Message "保留现有 PowerPoint/WPS 实例不退出 (hadExisting=$($session.HadExisting), initialCount=$initialCount, remaining=$remainingCount)"
            }
            Release-ComObject $application
        }
    }
}

function Get-FriendlyConvertError {
    param([string] $Message)

    if ($Message -match "ActiveX|80040154|无法创建|未找到可用的 Office") {
        return "未检测到可用的 Microsoft Office（Word/PowerPoint）或 WPS，无法转换为 PDF。"
    }
    if ($Message -match "拒绝访问|Access is denied|权限|正在使用|另一个进程") {
        return "无法读取或写入 PDF，可能是文件正被独占锁定，或当前文件夹没有写入权限。"
    }
    return "转换失败：$Message"
}

$totalFiles = $InputPath.Count
$fileIndex = 0

$results = @(foreach ($rawPath in $InputPath) {
    $fileIndex++
    $name = if ($rawPath) { [System.IO.Path]::GetFileName($rawPath) } else { "文件" }
    $targetPath = $null
    $tempWorkDir = $null

    try {
        if (-not (Test-Path -LiteralPath $rawPath -PathType Leaf)) {
            throw "找不到文件。"
        }

        $resolvedPath = (Resolve-Path -LiteralPath $rawPath -ErrorAction Stop).ProviderPath
        $extension = [System.IO.Path]::GetExtension($resolvedPath).ToLowerInvariant()

        $kind = if ($script:WordExtensions -contains $extension) {
            "Word"
        } elseif ($script:PowerPointExtensions -contains $extension) {
            "PowerPoint"
        } else {
            ""
        }

        if (-not $kind) {
            [pscustomobject]@{
                Ok      = $false
                Message = "$name：此格式暂不支持转为 PDF（仅支持 Word、PPT 常见格式）。"
            }
            continue
        }

        $baseProgress = [int] (($fileIndex - 1) * 100 / [math]::Max(1, $totalFiles))
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent ($baseProgress + 10) -Message "正在准备副本：$name"

        # 复制临时副本再交由 Office/WPS 打开，彻底隔离用户已打开的同名文件与 OneDrive 锁冲突
        $tempWorkDir = Join-Path $env:TEMP ("office-to-pdf-" + [guid]::NewGuid().ToString("N"))
        [void] (New-Item -ItemType Directory -Path $tempWorkDir -Force)
        $tempSource = Join-Path $tempWorkDir ("source" + $extension)
        Copy-Item -LiteralPath $resolvedPath -Destination $tempSource -Force

        $tempPdf = Join-Path $tempWorkDir "output.pdf"
        if ($OutputPath) {
            $targetPath = [System.IO.Path]::GetFullPath($OutputPath)
        } else {
            $directory = [System.IO.Path]::GetDirectoryName($resolvedPath)
            $stem = [System.IO.Path]::GetFileNameWithoutExtension($resolvedPath)
            $targetPath = Get-UniqueOutputPath -Directory $directory -Stem $stem -Suffix "-转PDF" -Extension ".pdf"
        }

        $engineLabel = if ($kind -eq "Word") { "Word" } else { "PowerPoint" }
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent ($baseProgress + 35) -Message "正在调用 $engineLabel 导出 PDF：$name"

        switch ($kind) {
            "Word"       { Convert-WordDocumentToPdf -SourcePath $tempSource -DestinationPath $tempPdf -ExportMode $Mode }
            "PowerPoint" { Convert-PresentationToPdf -SourcePath $tempSource -DestinationPath $tempPdf -ExportMode $Mode }
        }

        if (-not (Test-Path -LiteralPath $tempPdf -PathType Leaf)) {
            throw "Office/WPS 未生成 PDF 文件。"
        }

        $pdfInfo = Get-Item -LiteralPath $tempPdf
        if ($pdfInfo.Length -le 0) {
            throw "生成的 PDF 文件为空。"
        }

        $targetDir = Split-Path -Parent $targetPath
        if ($targetDir -and -not (Test-Path -LiteralPath $targetDir)) {
            [void] (New-Item -ItemType Directory -Path $targetDir -Force)
        }
        Move-Item -LiteralPath $tempPdf -Destination $targetPath -Force

        $outputBytes = (Get-Item -LiteralPath $targetPath).Length
        $sizeText = Format-ByteSize $outputBytes
        Write-ToolLog -Source "convert-to-pdf" -Message "转换成功：$resolvedPath -> $targetPath ($outputBytes bytes, Mode=$Mode)"
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent ([int] ($fileIndex * 100 / [math]::Max(1, $totalFiles))) -Message "已完成：$name"

        [pscustomobject]@{
            Ok          = $true
            OutputPath  = $targetPath
            OutputBytes = $outputBytes
            Message     = "$name：已生成 $([System.IO.Path]::GetFileName($targetPath))（$sizeText）"
        }
    } catch {
        $friendly = Get-FriendlyConvertError $_.Exception.Message
        Write-ToolLog -Source "convert-to-pdf" -Level "ERROR" -Message "转换失败：$rawPath -> $($_.Exception.Message)"
        if ($targetPath -and (Test-Path -LiteralPath $targetPath -PathType Leaf)) {
            Remove-FileQuietly $targetPath
        }
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent ([int] ($fileIndex * 100 / [math]::Max(1, $totalFiles))) -Message "失败：$name"
        [pscustomobject]@{
            Ok      = $false
            Message = "$name：$friendly"
        }
    } finally {
        Remove-DirectoryQuietly $tempWorkDir
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
})

$outputPayload = if ($results.Count -eq 1) { $results[0] } else { $results }
Write-JsonResultFile -ResultFile $ResultFile -Data $outputPayload

if ($Json) {
    $outputPayload | ConvertTo-Json -Depth 6 -Compress
    exit 0
}

if ($Quiet -or $ResultFile) {
    if ($Quiet -and -not $ResultFile) { $outputPayload }
    exit 0
}

Show-ResultDialog -Results $results -SuccessTitle "转为 PDF 完成" -FailureTitle "转为 PDF 完成（有失败项）"
