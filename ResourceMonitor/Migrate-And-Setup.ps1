# ==============================================================================
# Migrate-And-Setup.ps1
# Creates ONE root directory (default: C:\ResourceMonitor), moves all existing
# DiskMonitor / ResourceMonitor folders into it, stores encrypted secrets, and
# registers the Scheduled Task pointing to the single directory.
# ==============================================================================

param(
    [string]$TargetDir = "C:\ResourceMonitor",
    [switch]$SkipCredentials,
    [switch]$SkipScheduledTask,
    [switch]$EnableUptimeWatcher
)

$ErrorActionPreference = "Stop"

# Verify Administrator privileges (required for ACL lockdown and SYSTEM Scheduled Tasks)
$currentIdentity  = [Security.Principal.WindowsIdentity]::GetCurrent()
$currentPrincipal = New-Object Security.Principal.WindowsPrincipal($currentIdentity)
if (-not $currentPrincipal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw "Please run Migrate-And-Setup.ps1 from an elevated PowerShell prompt (Run as Administrator)."
}

# 1. Create unified directory structure (no Logs folder)
$subDirs = @("Config", "Scripts", "State", "Secrets", "Archive")
foreach ($sub in $subDirs) {
    New-Item -ItemType Directory -Path (Join-Path $TargetDir $sub) -Force | Out-Null
}
Write-Host "Created unified directory: $TargetDir" -ForegroundColor Cyan

# 2. Move any previously created folders into $TargetDir
$legacyFolders = @(
    "C:\Scripts\DiskMonitor",
    "C:\Scripts\ResourceMonitor",
    "$env:ProgramData\DiskMonitor",
    "$env:ProgramData\ResourceMonitor"
)

$sourceRoot = $PSScriptRoot
foreach ($oldPath in $legacyFolders) {
    $normOld = $oldPath.TrimEnd('\')
    if ((Test-Path $oldPath) -and ($normOld -ine $TargetDir.TrimEnd('\')) -and ($normOld -ine $sourceRoot.TrimEnd('\'))) {
        # Preserve active state/secrets before archiving the old folder
        $oldState = Get-ChildItem -Path $oldPath -Filter "*_state.json" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($oldState -and -not (Test-Path (Join-Path $TargetDir "State\resource_state.json"))) {
            Copy-Item $oldState.FullName (Join-Path $TargetDir "State\resource_state.json") -Force
        }

        $oldSecrets = Join-Path $oldPath "secrets.clixml"
        if ((Test-Path $oldSecrets) -and -not (Test-Path (Join-Path $TargetDir "Secrets\secrets.clixml"))) {
            Copy-Item $oldSecrets (Join-Path $TargetDir "Secrets\secrets.clixml") -Force
        }

        $stamp = (Get-Date).ToString("yyyyMMdd_HHmmss")
        $leafName = (Split-Path $oldPath -Parent | Split-Path -Leaf) + "_" + (Split-Path $oldPath -Leaf)
        $destArchive = Join-Path $TargetDir "Archive\${leafName}_${stamp}"
        Move-Item -Path $oldPath -Destination $destArchive -Force
        Write-Host "Moved legacy folder '$oldPath' -> '$destArchive'" -ForegroundColor Yellow
    }
}

# 3. Copy scripts/config/docs from package folder into $TargetDir if launched from elsewhere
if ($sourceRoot.TrimEnd('\') -ine $TargetDir.TrimEnd('\')) {
    $srcCfg = Join-Path $sourceRoot "Config\ResourceMonitorConfig.ps1"
    $srcDoc = Join-Path $sourceRoot "README.md"
    if (Test-Path $srcCfg) { Copy-Item $srcCfg (Join-Path $TargetDir "Config\ResourceMonitorConfig.ps1") -Force }
    if (Test-Path $srcDoc) { Copy-Item $srcDoc (Join-Path $TargetDir "README.md") -Force }

    Get-ChildItem -Path (Join-Path $sourceRoot "Scripts") -Filter "*.ps1" -ErrorAction SilentlyContinue | ForEach-Object {
        Copy-Item $_.FullName (Join-Path $TargetDir "Scripts\$($_.Name)") -Force
    }

    Copy-Item $MyInvocation.MyCommand.Path (Join-Path $TargetDir "Migrate-And-Setup.ps1") -Force
    Write-Host "Copied Config, Scripts, and README into $TargetDir" -ForegroundColor Green
}

# 4. Lock down Secrets folder permissions (SYSTEM + Administrators only)
$secretsPath = Join-Path $TargetDir "Secrets"
try {
    icacls $secretsPath /inheritance:r /grant:r "SYSTEM:(OI)(CI)F" "Administrators:(OI)(CI)F" | Out-Null
} catch {
    Write-Warning "Could not tighten ACL on ${secretsPath}: $($_.Exception.Message)"
}

# 5. Store AES-256 encrypted credentials (works under both Admin testing and SYSTEM Scheduled Task)
if (-not $SkipCredentials) {
    $meKey    = Read-Host "Enter ManageEngine API Key (leave blank to skip)" -AsSecureString
    $smtpPass = Read-Host "Enter Office 365 SMTP App Password (leave blank to skip)" -AsSecureString
    if ($meKey.Length -gt 0 -or $smtpPass.Length -gt 0) {
        $aesKeyFile = Join-Path $secretsPath "aes.key"
        $aesKey = New-Object byte[] 32
        $rng = [System.Security.Cryptography.RNGCryptoServiceProvider]::Create()
        try { $rng.GetBytes($aesKey) } finally { $rng.Dispose() }
        [System.IO.File]::WriteAllBytes($aesKeyFile, $aesKey)

        $secretsPayload = @{
            MEApiKey = if ($meKey.Length -gt 0) { ConvertFrom-SecureString -SecureString $meKey -Key $aesKey } else { "" }
            SmtpPass = if ($smtpPass.Length -gt 0) { ConvertFrom-SecureString -SecureString $smtpPass -Key $aesKey } else { "" }
        }
        $secretsJsonFile = Join-Path $secretsPath "secrets.json"
        $secretsPayload | ConvertTo-Json -Depth 4 | Set-Content -Path $secretsJsonFile -Encoding UTF8 -Force
        Write-Host "AES-256 encrypted secrets saved to $secretsJsonFile" -ForegroundColor Green
    } else {
        Write-Host "Skipped saving encrypted secrets (no input entered)." -ForegroundColor Yellow
    }
}

# 6. Register Scheduled Tasks under SYSTEM
if (-not $SkipScheduledTask) {
    if (Get-ScheduledTask -TaskName "DiskMonitor-OCI" -ErrorAction SilentlyContinue) {
        Disable-ScheduledTask -TaskName "DiskMonitor-OCI" | Out-Null
        Write-Host "Disabled legacy task 'DiskMonitor-OCI'." -ForegroundColor Yellow
    }

    $principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -LogonType ServiceAccount -RunLevel Highest
    $settings  = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 4)

    # 6a. Resource Monitor (CPU / Memory / Disk every 5 min)
    $resScript = Join-Path $TargetDir "Scripts\ResourceMonitor.ps1"
    $resAction = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$resScript`""
    $resTrigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) `
                  -RepetitionInterval (New-TimeSpan -Minutes 5) `
                  -RepetitionDuration (New-TimeSpan -Days 3650)
    Register-ScheduledTask -TaskName "OCI-ResourceMonitor" -Action $resAction -Trigger $resTrigger -Principal $principal -Settings $settings -Force | Out-Null
    Write-Host "Registered 'OCI-ResourceMonitor' (every 5 min)." -ForegroundColor Green

    # 6b. Graceful Server Shutdown Alert (triggered immediately on System Event ID 1074)
    $statusScript = Join-Path $TargetDir "Scripts\ServerStatusAlert.ps1"
    $shutAction   = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$statusScript`" -Action Shutdown"
    $cimTriggerClass = Get-CimClass -ClassName MSFT_TaskEventTrigger -Namespace Root/Microsoft/Windows/TaskScheduler
    $shutTrigger     = New-CimInstance -CimClass $cimTriggerClass -ClientOnly
    $shutTrigger.Enabled      = $true
    $shutTrigger.Subscription = "<QueryList><Query Id='0' Path='System'><Select Path='System'>*[System[Provider[@Name='User32'] and EventID=1074]]</Select></Query></QueryList>"
    Register-ScheduledTask -TaskName "OCI-ServerShutdownAlert" -Action $shutAction -Trigger $shutTrigger -Principal $principal -Settings $settings -Force | Out-Null
    Write-Host "Registered 'OCI-ServerShutdownAlert' (System Event ID 1074)." -ForegroundColor Green

    # 6c. Server Startup Notification (notifies team on boot after 45s delay; ticket stays On Hold for manual closure)
    $bootAction  = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$statusScript`" -Action Startup"
    $bootTrigger = New-ScheduledTaskTrigger -AtStartup
    $bootTrigger.Delay = "PT45S"
    Register-ScheduledTask -TaskName "OCI-ServerStartupRecovery" -Action $bootAction -Trigger $bootTrigger -Principal $principal -Settings $settings -Force | Out-Null
    Write-Host "Registered 'OCI-ServerStartupRecovery' (AtStartup + 45s delay)." -ForegroundColor Green

    # 6d. Optional External Server Uptime Watcher (enable on a central/always-on monitoring VM)
    if ($EnableUptimeWatcher) {
        $uptimeScript  = Join-Path $TargetDir "Scripts\Watch-ServerUptime.ps1"
        $uptimeAction  = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$uptimeScript`""
        $uptimeTrigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) `
                         -RepetitionInterval (New-TimeSpan -Minutes 5) `
                         -RepetitionDuration (New-TimeSpan -Days 3650)
        Register-ScheduledTask -TaskName "OCI-ServerUptimeWatcher" -Action $uptimeAction -Trigger $uptimeTrigger -Principal $principal -Settings $settings -Force | Out-Null
        Write-Host "Registered 'OCI-ServerUptimeWatcher' (every 5 min - watches `$MonitoredServers)." -ForegroundColor Green
    }
}

Write-Host "`nAll files and folders are now consolidated under: $TargetDir" -ForegroundColor Cyan
