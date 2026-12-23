# ==============================================================================
# Watch-ServerUptime.ps1
# External Server-Down / Hard-Shutdown Monitor (run on a central/bastion VM).
# Detects BOTH graceful shutdowns AND sudden crashes / hard power-offs by checking
# TCP port reachability (default RDP 3389) + ICMP ping on every server listed in
# $MonitoredServers inside Config\ResourceMonitorConfig.ps1.
#
# Ticket workflow (default $AutoCloseOnRecovery = $false):
#   Create P1 Ticket -> Add First Response -> Move to On Hold -> Outlook Alert.
#   When server returns online, adds an informational note & email while leaving
#   the ticket On Hold for manual root-cause notes and closure.
# ==============================================================================

param(
    [switch]$TestMode
)

$ErrorActionPreference = "Stop"

# ---- Load Config & Common Helpers ----
$BaseDir    = Split-Path -Path $PSScriptRoot -Parent
$ConfigPath = Join-Path $BaseDir "Config\ResourceMonitorConfig.ps1"
$CommonPath = Join-Path $PSScriptRoot "MonitorCommon.ps1"

if (-not (Test-Path $ConfigPath)) { throw "Configuration file not found at $ConfigPath" }
if (-not (Test-Path $CommonPath)) { throw "Common helper file not found at $CommonPath" }

. $ConfigPath
. $CommonPath

# ---- Prevent Overlapping Runs ----
if (Test-Path $UptimeLockFile) {
    $lockAge = (Get-Date) - (Get-Item $UptimeLockFile).LastWriteTime
    if ($lockAge.TotalMinutes -lt 10) {
        Write-Log "UptimeWatcher already running (lock age: $([math]::Round($lockAge.TotalSeconds))s). Exiting." "WARN"
        exit 0
    } else {
        Remove-Item $UptimeLockFile -Force -ErrorAction SilentlyContinue
    }
}
Set-Content -Path $UptimeLockFile -Value $PID -Force

function Test-ServerReachable {
    param(
        [string]$IP,
        [int]$Port = 3389,
        [int]$TimeoutMs = 3000
    )

    # 1. Fast TCP port test (works even when ICMP ping is blocked by OCI NSG/Firewall)
    if ($Port -gt 0) {
        $client = $null
        try {
            $client = New-Object System.Net.Sockets.TcpClient
            $iar = $client.BeginConnect($IP, $Port, $null, $null)
            if ($iar.AsyncWaitHandle.WaitOne($TimeoutMs, $false)) {
                $client.EndConnect($iar)
                return $true
            }
        } catch {
            # Fall through to ICMP check
        } finally {
            if ($client) { $client.Close() }
        }
    }

    # 2. ICMP Ping fallback
    try {
        if (Test-Connection -ComputerName $IP -Count 2 -Quiet -ErrorAction SilentlyContinue) {
            return $true
        }
    } catch {}

    return $false
}

try {
    Write-Log "===== External Server Uptime Watcher started ====="

    if ([string]::IsNullOrWhiteSpace($MEApiKey)) {
        throw "ManageEngine API key is not configured."
    }

    $meta      = Get-LocalServerMetadata
    $watcher   = $meta.Hostname
    $timestamp = $meta.Timestamp

    $effProject      = Get-EffectiveProjectName
    $projectPrefix   = if (-not [string]::IsNullOrWhiteSpace($effProject)) { "[$effProject] " } else { "" }
    $projectDescLine = if (-not [string]::IsNullOrWhiteSpace($effProject)) { "Project Name: $effProject`r`n" } else { "" }

    if ($TestMode) {
        Write-Log "UptimeWatcher -TestMode: Checking $($MonitoredServers.Count) configured server(s)..."
        foreach ($srv in $MonitoredServers) {
            $port = if ($srv.Port) { [int]$srv.Port } else { 3389 }
            $up   = Test-ServerReachable -IP $srv.IP -Port $port
            Write-Log "TEST: $($srv.Name) ($($srv.IP):$port) -> $(if ($up) { 'ONLINE' } else { 'UNREACHABLE / DOWN' })"
        }
        Write-Log "===== UptimeWatcher -TestMode completed ====="
        return
    }

    if (-not $MonitoredServers -or $MonitoredServers.Count -eq 0) {
        Write-Log "No target servers configured in `$MonitoredServers inside ResourceMonitorConfig.ps1. Skipping." "WARN"
        return
    }

    $state = Get-JsonState -FilePath $UptimeStateFile

    foreach ($srv in $MonitoredServers) {
        $targetName = [string]$srv.Name
        $targetIP   = [string]$srv.IP
        $targetPort = if ($srv.Port) { [int]$srv.Port } else { 3389 }
        $stateKey   = "$targetName|ServerDown"

        # Clear local tracking if engineer already manually resolved/closed the ticket in SDP
        if ($state.ContainsKey($stateKey) -and $state[$stateKey].TicketId) {
            $trackedId = [string]$state[$stateKey].TicketId
            if (Test-METicketResolvedOrClosed -TicketId $trackedId) {
                Write-Log "Ticket #$trackedId ($targetName) is already Resolved/Closed in ManageEngine. Clearing local tracking state."
                $state.Remove($stateKey)
            }
        }

        $isUp = Test-ServerReachable -IP $targetIP -Port $targetPort
        Write-Log "Uptime check: $targetName ($targetIP:$targetPort) -> $(if ($isUp) { 'ONLINE' } else { 'DOWN / UNREACHABLE' })"

        if ($isUp) {
            # ---- SERVER ONLINE ----
            if ($state.ContainsKey($stateKey)) {
                $entry = $state[$stateKey]
                if ($entry.TicketId) {
                    $ticketId = [string]$entry.TicketId

                    if ($AutoCloseOnRecovery) {
                        Write-Log "RECOVERY: $targetName ($targetIP) is ONLINE again. Auto-closing Ticket #$ticketId"
                        $resText = "Automated resolution: Server $targetName ($targetIP) is reachable again on port $targetPort/ICMP as verified by $watcher at $timestamp."
                        Add-MENote -TicketId $ticketId -NoteText $resText -MarkFirstResponse $false | Out-Null

                        $closedOk = Close-METicket -TicketId $ticketId -ResolutionText $resText
                        if ($closedOk) {
                            $state.Remove($stateKey)
                            Save-JsonState -State $state -FilePath $UptimeStateFile

                            $subj = "RESOLVED: $projectPrefix$targetName - Server Back Online - Ticket #$ticketId - OCI"
                            $body = Format-RecoveryEmailBody -ServerName $targetName -IPAddress $targetIP -AlertType "Server Down" `
                                        -CurrentValue "Online (Port $targetPort / ICMP reachable)" `
                                        -Threshold "Reachable on TCP $targetPort / ICMP" `
                                        -RecoveryTime $timestamp -TicketId $ticketId -AutoClosed $true -Project $effProject
                            Send-AlertEmail -Subject $subj -HtmlBody $body
                        }
                    }
                    else {
                        if (-not $entry.RecoveryNotified) {
                            Write-Log "RECOVERY: $targetName ($targetIP) is ONLINE again. Leaving Ticket #$ticketId On Hold for manual closure."
                            $infoNote = "Automated status update: ${projectPrefix}Server $targetName ($targetIP) is reachable again on port $targetPort/ICMP (verified by $watcher at $timestamp). Ticket remains On Hold for manual root-cause description, resolution notes, and closure."
                            Add-MENote -TicketId $ticketId -NoteText $infoNote -MarkFirstResponse $false | Out-Null

                            $state[$stateKey].RecoveryNotified = $true
                            $state[$stateKey].RecoveredAt      = $timestamp
                            $state[$stateKey].UpdatedAt        = $timestamp
                            Save-JsonState -State $state -FilePath $UptimeStateFile

                            $subj = "RECOVERED (Manual Closure Pending): $projectPrefix$targetName - Server Back Online - Ticket #$ticketId - OCI"
                            $body = Format-RecoveryEmailBody -ServerName $targetName -IPAddress $targetIP -AlertType "Server Down" `
                                        -CurrentValue "Online (Port $targetPort / ICMP reachable)" `
                                        -Threshold "Reachable on TCP $targetPort / ICMP" `
                                        -RecoveryTime $timestamp -TicketId $ticketId -AutoClosed $false -Project $effProject
                            Send-AlertEmail -Subject $subj -HtmlBody $body
                        }
                    }
                } else {
                    # Clear transient failure counter before a ticket was ever opened
                    $state.Remove($stateKey)
                }
            }
        }
        else {
            # ---- SERVER DOWN / SHUTDOWN ----
            $failCount = 1
            $existingTicketId = $null
            if ($state.ContainsKey($stateKey)) {
                $failCount = ([int]$state[$stateKey].FailCount) + 1
                $existingTicketId = $state[$stateKey].TicketId
            }

            if ($existingTicketId) {
                $state[$stateKey].FailCount = $failCount
                $state[$stateKey].UpdatedAt = $timestamp
            }
            elseif ($failCount -ge $DownFailureThreshold) {
                Write-Log "CRITICAL: $targetName ($targetIP) unreachable for $failCount consecutive check(s). Creating P1 ticket."

                $subject = "ALARM: $projectPrefix$targetName - Server Down ($MEPriorityCrit) - OCI"
                $desc = @"
${projectDescLine}Server Name: $targetName
IP Address: $targetIP
Alert Type: Server Down
Check Failed: TCP Port $targetPort and ICMP Ping unreachable
Consecutive Failures: $failCount
Detected By: $watcher
Detection Time: $timestamp

Server appears to be in Shutdown / Powered Off / Unreachable state.
Automated alert generated by Watch-ServerUptime.ps1 on OCI Windows Server.
"@
                $ticketId = New-METicket -Subject $subject -Description $desc -Priority $MEPriorityCrit `
                                         -TargetHostName $targetName -TargetHostIP $targetIP
                if ($ticketId) {
                    $holdComment = if (-not [string]::IsNullOrWhiteSpace($MEOnHoldComment)) { $MEOnHoldComment } else { "Working In_Progress" }
                    Add-MENote -TicketId $ticketId -NoteText $holdComment -MarkFirstResponse $true | Out-Null
                    Set-METicketOnHold -TicketId $ticketId -Comment $holdComment | Out-Null

                    $state[$stateKey] = @{
                        TicketId         = $ticketId
                        ProjectName      = $effProject
                        Server           = $targetName
                        IP               = $targetIP
                        FailCount        = $failCount
                        CreatedAt        = $timestamp
                        UpdatedAt        = $timestamp
                        RecoveryNotified = $false
                    }
                    Save-JsonState -State $state -FilePath $UptimeStateFile

                    $body = Format-AlertEmailBody `
                        -ServerName $targetName `
                        -IPAddress $targetIP `
                        -AlertType "Server Down" `
                        -Severity "Critical ($MEPriorityCrit)" `
                        -CurrentValue "Unreachable ($failCount consecutive failed checks on TCP $targetPort & ICMP)" `
                        -Threshold "$DownFailureThreshold consecutive failed checks" `
                        -DetectionTime $timestamp `
                        -TicketId $ticketId `
                        -Project $effProject
                    Send-AlertEmail -Subject $subject -HtmlBody $body
                }
            }
            else {
                Write-Log "Transient failure ($failCount / $DownFailureThreshold) for $targetName ($targetIP). Waiting for confirmation." "WARN"
                $state[$stateKey] = @{
                    TicketId         = $null
                    Server           = $targetName
                    IP               = $targetIP
                    FailCount        = $failCount
                    UpdatedAt        = $timestamp
                    RecoveryNotified = $false
                }
            }
        }
    }

    Save-JsonState -State $state -FilePath $UptimeStateFile
    Write-Log "===== External Server Uptime Watcher completed ====="
}
catch {
    Write-Log "UptimeWatcher FATAL ERROR: $($_.Exception.Message)" "ERROR"
    exit 1
}
finally {
    Remove-Item -Path $UptimeLockFile -Force -ErrorAction SilentlyContinue
}
