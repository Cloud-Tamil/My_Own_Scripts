# ==============================================================================
# ResourceMonitor.ps1
# Monitors Disk (<2 GB), CPU (80%/90%), and Memory (80%/90%) on Windows Server,
# and checks pending local Shutdown tickets after boot.
#
# Ticket workflow (default $AutoCloseOnRecovery = $false):
#   Create Ticket (Open) -> Add First Response -> Move to On Hold -> Outlook Email.
#   Tickets remain On Hold so the team can manually add root-cause descriptions,
#   resolution notes, and close them in ManageEngine SDP.
# ==============================================================================

param(
    [switch]$TestMode
)

$ErrorActionPreference = "Stop"

# ---- Load Configuration & Shared Helpers ----
$BaseDir    = Split-Path -Path $PSScriptRoot -Parent
$ConfigPath = Join-Path $BaseDir "Config\ResourceMonitorConfig.ps1"
$CommonPath = Join-Path $PSScriptRoot "MonitorCommon.ps1"

if (-not (Test-Path $ConfigPath)) { throw "Configuration file not found at $ConfigPath" }
if (-not (Test-Path $CommonPath)) { throw "Common helper file not found at $CommonPath" }

. $ConfigPath
. $CommonPath

# ---- Prevent Overlapping Runs ----
if (Test-Path $LockFile) {
    $lockAge = (Get-Date) - (Get-Item $LockFile).LastWriteTime
    if ($lockAge.TotalMinutes -lt 10) {
        Write-Log "Another instance is already running (lock age: $([math]::Round($lockAge.TotalSeconds))s). Exiting." "WARN"
        exit 0
    } else {
        Write-Log "Stale lock file detected (>10 min). Removing and continuing." "WARN"
        Remove-Item $LockFile -Force -ErrorAction SilentlyContinue
    }
}
Set-Content -Path $LockFile -Value $PID -Force

try {
    Write-Log "===== Resource monitoring run started (Root: $BaseDir) ====="

    if ([string]::IsNullOrWhiteSpace($MEApiKey)) {
        throw "ManageEngine API key is not configured. Run Migrate-And-Setup.ps1 first."
    }

    $meta      = Get-LocalServerMetadata
    $hostname  = $meta.Hostname
    $privateIP = $meta.PrivateIP
    $timestamp = $meta.Timestamp

    $effProject      = Get-EffectiveProjectName
    $projectPrefix   = if (-not [string]::IsNullOrWhiteSpace($effProject)) { "[$effProject] " } else { "" }
    $projectDescLine = if (-not [string]::IsNullOrWhiteSpace($effProject)) { "Project Name: $effProject`r`n" } else { "" }

    # ==========================================================================
    # Core Metric Alert & Lifecycle Processor
    # ==========================================================================
    function Invoke-MetricCheck {
        param(
            [string]$MetricKey,
            [string]$AlertType,
            [ValidateSet("Recovered", "Warning", "Critical")][string]$Severity,
            [string]$CurrentValue,
            [string]$ThresholdText,
            [hashtable]$State
        )

        $stateKey = "$hostname|$MetricKey"
        $hasOpenTicket = $State.ContainsKey($stateKey)

        # If a ticket is tracked locally, verify whether the team already manually resolved/closed it in SDP
        if ($hasOpenTicket) {
            $trackedId = [string]$State[$stateKey].TicketId
            if (Test-METicketResolvedOrClosed -TicketId $trackedId) {
                Write-Log "Ticket #$trackedId ($MetricKey) is already Resolved/Closed in ManageEngine. Clearing local tracking state."
                $State.Remove($stateKey)
                Save-JsonState -State $State -FilePath $TicketStateFile
                $hasOpenTicket = $false
            }
        }

        # ---- CASE 1: RECOVERED ----
        if ($Severity -eq "Recovered") {
            if ($hasOpenTicket) {
                $ticket   = $State[$stateKey]
                $ticketId = [string]$ticket.TicketId

                if ($AutoCloseOnRecovery) {
                    Write-Log "RECOVERY: $MetricKey is $CurrentValue. Auto-closing Ticket #$ticketId"
                    $resText = "Automated resolution: $AlertType ($MetricKey) on $hostname ($privateIP) recovered to $CurrentValue (Threshold: $ThresholdText) at $timestamp."
                    Add-MENote -TicketId $ticketId -NoteText $resText -MarkFirstResponse $false | Out-Null

                    $closedOk = Close-METicket -TicketId $ticketId -ResolutionText $resText
                    if ($closedOk) {
                        $State.Remove($stateKey)
                        Save-JsonState -State $State -FilePath $TicketStateFile

                        $subj = "RESOLVED: $projectPrefix$hostname - $AlertType ($MetricKey) Recovered - Ticket #$ticketId - OCI"
                        $body = Format-RecoveryEmailBody -ServerName $hostname -IPAddress $privateIP -AlertType $AlertType `
                                    -CurrentValue $CurrentValue -Threshold $ThresholdText -RecoveryTime $timestamp `
                                    -TicketId $ticketId -AutoClosed $true -Project $effProject
                        Send-AlertEmail -Subject $subj -HtmlBody $body
                    }
                }
                else {
                    # Manual resolution & closure mode: leave ticket On Hold, notify once
                    if (-not $ticket.RecoveryNotified) {
                        Write-Log "RECOVERY: $MetricKey is $CurrentValue. Leaving Ticket #$ticketId On Hold for manual resolution & closure."
                        $infoNote = "Automated status update: ${projectPrefix}$AlertType ($MetricKey) on $hostname ($privateIP) returned to normal ($CurrentValue, Threshold: $ThresholdText) at $timestamp. Ticket remains On Hold for manual root-cause description, resolution notes, and closure."
                        Add-MENote -TicketId $ticketId -NoteText $infoNote -MarkFirstResponse $false | Out-Null

                        $State[$stateKey].RecoveryNotified = $true
                        $State[$stateKey].RecoveredAt      = $timestamp
                        $State[$stateKey].LastValue        = $CurrentValue
                        $State[$stateKey].UpdatedAt        = $timestamp
                        Save-JsonState -State $State -FilePath $TicketStateFile

                        $subj = "RECOVERED (Manual Closure Pending): $projectPrefix$hostname - $AlertType ($MetricKey) - Ticket #$ticketId - OCI"
                        $body = Format-RecoveryEmailBody -ServerName $hostname -IPAddress $privateIP -AlertType $AlertType `
                                    -CurrentValue $CurrentValue -Threshold $ThresholdText -RecoveryTime $timestamp `
                                    -TicketId $ticketId -AutoClosed $false -Project $effProject
                        Send-AlertEmail -Subject $subj -HtmlBody $body
                    }
                }
            }
            return
        }

        # ---- CASE 2: BREACH (WARNING OR CRITICAL) ----
        $priority      = if ($Severity -eq "Critical") { $MEPriorityCrit } else { $MEPriorityWarn }
        $severityLabel = "$Severity ($priority)"

        if (-not $hasOpenTicket) {
            $subject = "ALARM: $projectPrefix$hostname - $AlertType ($MetricKey) $severityLabel - OCI"
            $desc = @"
${projectDescLine}Server Name: $hostname
IP Address: $privateIP
Alert Type: $AlertType
Metric: $MetricKey
Severity: $severityLabel
Current Value: $CurrentValue
Threshold: $ThresholdText
Detection Time: $timestamp

Automated alert generated by ResourceMonitor.ps1 on OCI Windows Server.
"@
            $ticketId = New-METicket -Subject $subject -Description $desc -Priority $priority `
                                     -TargetHostName $hostname -TargetHostIP $privateIP
            if (-not $ticketId) { return }

            # 1. Add First Response
            $holdComment = if (-not [string]::IsNullOrWhiteSpace($MEOnHoldComment)) { $MEOnHoldComment } else { "Working In_Progress" }
            Add-MENote -TicketId $ticketId -NoteText $holdComment -MarkFirstResponse $true | Out-Null

            # 2. Move to On Hold with comment "Working In_Progress" (stop here — team resolves and closes manually)
            Set-METicketOnHold -TicketId $ticketId -Comment $holdComment | Out-Null

            # 3. Persist state immediately
            $State[$stateKey] = @{
                TicketId         = $ticketId
                ProjectName      = $effProject
                Metric           = $MetricKey
                AlertType        = $AlertType
                Severity         = $Severity
                Priority         = $priority
                CreatedAt        = $timestamp
                LastValue        = $CurrentValue
                UpdatedAt        = $timestamp
                RecoveryNotified = $false
            }
            Save-JsonState -State $State -FilePath $TicketStateFile

            # 4. Send Outlook alert email using standard template
            $body = Format-AlertEmailBody -ServerName $hostname -IPAddress $privateIP -AlertType $AlertType `
                        -Severity $severityLabel -CurrentValue $CurrentValue -Threshold $ThresholdText `
                        -DetectionTime $timestamp -TicketId $ticketId -Project $effProject
            Send-AlertEmail -Subject $subject -HtmlBody $body
        }
        else {
            $ticket   = $State[$stateKey]
            $ticketId = [string]$ticket.TicketId

            if ($ticket.Severity -eq "Warning" -and $Severity -eq "Critical") {
                Write-Log "ESCALATION: $MetricKey moved from Warning to Critical ($CurrentValue). Updating Ticket #$ticketId to $priority."
                $newSubject = "ALARM: $projectPrefix$hostname - $AlertType ($MetricKey) Critical ($priority) - OCI"
                Set-METicketPriority -TicketId $ticketId -Priority $priority -NewSubject $newSubject | Out-Null

                $escNote = "Automated escalation: ${projectPrefix}$AlertType ($MetricKey) on $hostname ($privateIP) increased to $CurrentValue (Threshold: $ThresholdText) at $timestamp. Priority escalated from $($ticket.Priority) to $priority."
                Add-MENote -TicketId $ticketId -NoteText $escNote -MarkFirstResponse $false | Out-Null

                $State[$stateKey].Severity         = "Critical"
                $State[$stateKey].Priority         = $priority
                $State[$stateKey].LastValue        = $CurrentValue
                $State[$stateKey].UpdatedAt        = $timestamp
                $State[$stateKey].RecoveryNotified = $false
                Save-JsonState -State $State -FilePath $TicketStateFile

                $body = Format-AlertEmailBody -ServerName $hostname -IPAddress $privateIP -AlertType $AlertType `
                            -Severity "Critical ($priority) - Escalated" -CurrentValue $CurrentValue `
                            -Threshold $ThresholdText -DetectionTime $timestamp -TicketId $ticketId -Project $effProject
                Send-AlertEmail -Subject $newSubject -HtmlBody $body
            }
            else {
                $State[$stateKey].LastValue = $CurrentValue
                $State[$stateKey].UpdatedAt = $timestamp
            }
        }
    }

    # ==========================================================================
    # Optional Self-Test Mode (-TestMode): Verifies ManageEngine API + SMTP Mail
    # ==========================================================================
    if ($TestMode) {
        Write-Log "Running in -TestMode (checking ManageEngine API & Outlook SMTP for Account '$MEAccount')..."
        $acctResolved = Resolve-MEAccount
        $reqResolved  = Resolve-MERequester -AccountObj $acctResolved

        # Query only tickets belonging to the configured MSP Account (e.g. J&B Medical)
        $listInfo = @{ row_count = 3 }
        if ($acctResolved -and $acctResolved.ContainsKey("id")) {
            $listInfo["search_fields"] = @{ "account.id" = $acctResolved["id"] }
        } elseif (-not [string]::IsNullOrWhiteSpace($MEAccount)) {
            $listInfo["search_criteria"] = @{
                field     = "account.name"
                condition = "contains"
                value     = $MEAccount.Trim()
            }
        }

        $apiCheck = Invoke-MEApi -Method GET -Endpoint "requests" -Payload @{ list_info = $listInfo }
        if ($apiCheck) {
            Write-Log "TEST PASS: ManageEngine SDP API connectivity & authentication succeeded."
            if ($acctResolved) { Write-Log "TEST INFO: Account payload   -> $($acctResolved | ConvertTo-Json -Compress)" }
            if ($reqResolved)  { Write-Log "TEST INFO: Requester payload -> $($reqResolved | ConvertTo-Json -Compress)" }
            $onHoldResolved = Resolve-MEOnHoldStatus
            if ($onHoldResolved) {
                Write-Log "TEST INFO: On-Hold status    -> $($onHoldResolved.Label)"
            } else {
                Write-Log "TEST INFO: On-Hold status    -> Will auto-probe ($MEStatusOnHold / Onhold / On-Hold / On Hold)"
            }
            $allStatuses = @(Get-MERequestStatuses)
            if ($allStatuses.Count -gt 0) {
                $statusSummary = ($allStatuses | ForEach-Object { "$($_.name) (ID $($_.id))" }) -join ", "
                Write-Log "TEST INFO: Available statuses -> $statusSummary"
            }

            $matchingReqs = @()
            if ($apiCheck.requests) {
                $matchingReqs = @($apiCheck.requests)
                if (-not [string]::IsNullOrWhiteSpace($MEAccount)) {
                    $matchingReqs = @($matchingReqs | Where-Object { $_.account -and $_.account.name -like "*$($MEAccount.Trim())*" })
                }
            }

            if ($matchingReqs.Count -gt 0) {
                foreach ($r in $matchingReqs) {
                    $acctName = if ($r.account) { "$($r.account.name) (ID $($r.account.id))" } else { "N/A" }
                    $reqName  = if ($r.requester) { "$($r.requester.name) <$($r.requester.email_id)>" } else { "N/A" }
                    $catName  = if ($r.category) { $r.category.name } else { "N/A" }
                    $grpName  = if ($r.group) { $r.group.name } else { "N/A" }
                    $siteName = if ($r.site) { $r.site.name } else { "N/A" }
                    Write-Log "TEST INFO: $MEAccount Ticket #$($r.id) | Account=$acctName | Requester=$reqName | Category=$catName | Group=$grpName | Site=$siteName"
                }
            } else {
                Write-Log "TEST INFO: No recent tickets matched Account '$MEAccount'. Verify exact Account spelling in iAssure." "WARN"
            }
        } else {
            Write-Log "TEST FAIL: ManageEngine SDP API check failed. Review error above." "ERROR"
        }

        $testBody = Format-AlertEmailBody `
            -ServerName $hostname `
            -IPAddress $privateIP `
            -AlertType "Test Notification (Connectivity Check)" `
            -Severity "Test Only (No Ticket Created)" `
            -CurrentValue "Outlook SMTP & ManageEngine SDP API verified" `
            -Threshold "N/A (Test Mode)" `
            -DetectionTime $timestamp `
            -Project $effProject
        Send-AlertEmail -Subject "TEST: $projectPrefix$hostname - Server Monitoring Verification - OCI" -HtmlBody $testBody
        Write-Log "===== TestMode completed ====="
        return
    }

    # ==========================================================================
    # Fallback Startup Check: Notify/sync any pending local Shutdown ticket
    # ==========================================================================
    $shutdownState = Get-JsonState -FilePath $ShutdownStateFile
    if ($shutdownState.ContainsKey("$hostname|ServerShutdown")) {
        $statusScript = Join-Path $PSScriptRoot "ServerStatusAlert.ps1"
        if (Test-Path $statusScript) {
            Write-Log "Pending shutdown ticket detected on running server; invoking Startup status check..."
            & $statusScript -Action Startup
        }
    }

    # ==========================================================================
    # Collect Metrics & Run Checks
    # ==========================================================================
    $ticketState = Get-JsonState -FilePath $TicketStateFile

    # --- 1. CPU Utilization (3-sample average with CIM fallback) ---
    $cpuUsage = $null
    try {
        $samples = (Get-Counter '\Processor(_Total)\% Processor Time' -SampleInterval 1 -MaxSamples 3 -ErrorAction Stop).CounterSamples
        $avgCpu = ($samples | Measure-Object -Property CookedValue -Average).Average
        $cpuUsage = if ($null -ne $avgCpu) { [math]::Round([double]$avgCpu, 2) } else { 0 }
    } catch {
        Write-Log "Perf counter CPU check failed, using Win32_Processor fallback: $($_.Exception.Message)" "WARN"
        $procs = Get-CimInstance Win32_Processor
        $avgCpu = ($procs | Measure-Object -Property LoadPercentage -Average).Average
        $cpuUsage = if ($null -ne $avgCpu) { [math]::Round([double]$avgCpu, 2) } else { 0 }
    }

    $cpuSeverity = "Recovered"
    $cpuThresh   = "< $CpuWarningPercent%"
    if ($cpuUsage -ge $CpuCriticalPercent) {
        $cpuSeverity = "Critical"
        $cpuThresh   = ">= $CpuCriticalPercent%"
    } elseif ($cpuUsage -ge $CpuWarningPercent) {
        $cpuSeverity = "Warning"
        $cpuThresh   = ">= $CpuWarningPercent%"
    }
    Write-Log "CPU Utilization: $cpuUsage% ($cpuSeverity)"
    Invoke-MetricCheck -MetricKey "CPU" -AlertType "High CPU Utilization" -Severity $cpuSeverity `
                       -CurrentValue "$cpuUsage%" -ThresholdText $cpuThresh -State $ticketState

    # --- 2. Memory Utilization ---
    $os = Get-CimInstance Win32_OperatingSystem
    $totalMemKB = [double]$os.TotalVisibleMemorySize
    $freeMemKB  = [double]$os.FreePhysicalMemory
    $usedMemPct = if ($totalMemKB -gt 0) { [math]::Round((($totalMemKB - $freeMemKB) / $totalMemKB) * 100, 2) } else { 0 }
    $freeMemGB  = [math]::Round($freeMemKB / 1MB, 2)
    $totalMemGB = [math]::Round($totalMemKB / 1MB, 2)

    $memSeverity = "Recovered"
    $memThresh   = "< $MemWarningPercent%"
    if ($usedMemPct -ge $MemCriticalPercent) {
        $memSeverity = "Critical"
        $memThresh   = ">= $MemCriticalPercent%"
    } elseif ($usedMemPct -ge $MemWarningPercent) {
        $memSeverity = "Warning"
        $memThresh   = ">= $MemWarningPercent%"
    }
    Write-Log "Memory Utilization: $usedMemPct% ($freeMemGB GB free / $totalMemGB GB total) ($memSeverity)"
    Invoke-MetricCheck -MetricKey "Memory" -AlertType "High Memory Utilization" -Severity $memSeverity `
                       -CurrentValue "$usedMemPct% ($freeMemGB GB free / $totalMemGB GB)" -ThresholdText $memThresh -State $ticketState

    # --- 3. Local Fixed Disks (Threshold: Free Space < 2 GB) ---
    $drives = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3"
    foreach ($drive in $drives) {
        if (-not $drive.Size -or $drive.Size -le 0) { continue }
        $driveLetter = $drive.DeviceID
        $freeGB      = [math]::Round($drive.FreeSpace / 1GB, 2)
        $totalGB     = [math]::Round($drive.Size / 1GB, 2)

        $diskSeverity = if ($freeGB -lt $DiskFreeThresholdGB) { "Critical" } else { "Recovered" }
        Write-Log "Disk $driveLetter Free: $freeGB GB / $totalGB GB ($diskSeverity)"

        Invoke-MetricCheck `
            -MetricKey "Disk $driveLetter" `
            -AlertType "Low Disk Space" `
            -Severity $diskSeverity `
            -CurrentValue "Drive $driveLetter - $freeGB GB Free (of $totalGB GB)" `
            -ThresholdText "< $DiskFreeThresholdGB GB Free" `
            -State $ticketState
    }

    Save-JsonState -State $ticketState -FilePath $TicketStateFile
    Write-Log "===== Resource monitoring run completed ====="
}
catch {
    Write-Log "FATAL ERROR: $($_.Exception.Message)" "ERROR"
    exit 1
}
finally {
    Remove-Item -Path $LockFile -Force -ErrorAction SilentlyContinue
}
