param(
    [switch]$Restore,
    [switch]$RestartExplorer,
    [switch]$HideToDesk
)

$ErrorActionPreference = 'Stop'
$blockedPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked'

$clsidMap = [ordered]@{
    '{AF1D7D2F-6AE8-4BAA-ABFA-738201F4871C}' = 'WPS Office (kwpsshellext)'
    '{67F4D210-BFC2-4ADD-9A2A-C9B9E1F42C4F}' = 'WPS Office (qingshellext)'
    '{AA147FFB-0B1F-4BB1-9B1E-8D062B35C146}' = 'WPS Office (QingNseContextMenu)'
    '{EE15C2BD-CECB-49F8-A113-CA1BFC528F5B}' = 'Google Drive (DriveFS 28 or later)'
    '{09A47860-11B0-4DA5-AFA5-26D86198A780}' = 'Microsoft Defender (EPP)'
}

if ($Restore) {
    if (Test-Path -LiteralPath $blockedPath) {
        foreach ($k in $clsidMap.Keys) {
            Remove-ItemProperty -LiteralPath $blockedPath -Name $k -ErrorAction SilentlyContinue
            Write-Output "[已恢复] $k -> $($clsidMap[$k])"
        }
    }
    $tdCu = 'HKCU:\Software\Classes\*\shell\ToDeskSendFile'
    if (Test-Path -LiteralPath $tdCu) {
        Remove-ItemProperty -LiteralPath $tdCu -Name 'LegacyDisable' -ErrorAction SilentlyContinue
        Write-Output "[已恢复] ToDeskSendFile LegacyDisable"
    }
} else {
    New-Item -Path $blockedPath -Force | Out-Null
    foreach ($k in $clsidMap.Keys) {
        Set-ItemProperty -LiteralPath $blockedPath -Name $k -Value $clsidMap[$k] -Type String
        Write-Output "[已屏蔽] $k -> $($clsidMap[$k])"
    }
    if ($HideToDesk) {
        $tdCu = 'HKCU:\Software\Classes\*\shell\ToDeskSendFile'
        New-Item -Path $tdCu -Force | Out-Null
        Set-ItemProperty -LiteralPath $tdCu -Name 'LegacyDisable' -Value '' -Type String
        Write-Output "[已写入] HKCU LegacyDisable -> ToDeskSendFile"
        Write-Output "提示：若 ToDesk 仍显示，请以管理员权限删除 HKLM\SOFTWARE\Classes\*\shell\ToDeskSendFile（建议先 reg export 备份）。"
    }
}

if ($RestartExplorer) {
    Stop-Process -Name explorer -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2
    if (-not (Get-Process -Name explorer -ErrorAction SilentlyContinue)) {
        Start-Process explorer.exe
    }
    Write-Output "[已刷新] explorer.exe"
}
