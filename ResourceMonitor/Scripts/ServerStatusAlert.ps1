# ==============================================================================
# ServerStatusAlert.ps1
# Handles local Windows Server Shutdown alerts (Event ID 1074) and post-boot
# recovery status updates.
#
# Ticket workflow (default $AutoCloseOnRecovery = $false):
#   - Shutdown: Create P1 Ticket -> Add First Response -> Move to On Hold -> Email
#   - Startup:  Post informational back-online note & email; leave ticket On Hold
#               for manual root-cause notes & closure. Clears state once manually
#               resolved/closed in ManageEngine.
#
# Usage:
#   Shutdown trigger (automatic via Event 1074):
#       .\ServerStatusAlert.ps1 -Action Shutdown
#   Startup notification / state sync (automatic AtStartup + ResourceMonitor):
#       .\ServerStatusAlert.ps1 -Action Startup
#   Safe manual tests (no actual shutdown required):
#       .\ServerStatusAlert.ps1 -Action Shutdown -Simulate
#       .\ServerStatusAlert.ps1 -Action Startup  -Simulate
# ==============================================================================

param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("Shutdown", "Startup")]
    [string]$Action,

    [switch]$Simulate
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

try {
    if ([string]::IsNullOrWhiteSpace($MEApiKey)) {
        throw "ManageEngine API key is not configured."
    }

    $meta      = Get-LocalServerMetadata
    $hostname  = $meta.Hostname
    $privateIP = $meta.PrivateIP
    $timestamp = $meta.Timestamp

    $effProject      = Get-EffectiveProjectName
    $projectPrefix   = if (-not [string]::IsNullOrWhiteSpace($effProject)) { "[$effProject] " } else { "" }
    $projectDescLine = if (-not [string]::IsNullOrWhiteSpace($effProject)) { "Project Name: $effProject`r`n" } else { "" }

    $state    = Get-JsonState -FilePath $ShutdownStateFile
    $stateKey = "$hostname|ServerShutdown"

    # Sync local state if the team already manually resolved/closed the ticket in ManageEngine
    if ($state.ContainsKey($stateKey)) {
        $existingId = [string]$state[$stateKey].TicketId
        if (Test-METicketResolvedOrClosed -TicketId $existingId) {
            Write-Log "Tracked shutdown Ticket #$existingId is already Resolved/Closed in ManageEngine. Clearing local state."
            $state.Remove($stateKey)
            Save-JsonState -State $state -FilePath $ShutdownStateFile
        }
    }

    # ==========================================================================
    # SHUTDOWN ACTION: Create P1 Ticket -> First Response -> On Hold -> Email
    # ==========================================================================
    if ($Action -eq "Shutdown") {
        Write-Log "===== ServerStatusAlert (Shutdown) triggered (Simulate=$Simulate) ====="

        $shutdownType = "power off"
        $initiatedBy  = "System / Unknown"
        $reasonText   = "Windows shutdown initiated"

        if (-not $Simulate) {
            try {
                $evt = Get-WinEvent -FilterHashtable @{ LogName = 'System'; Id = 1074 } -MaxEvents 1 -ErrorAction Stop
                if ($evt -and $evt.Properties.Count -ge 7) {
                    $shutdownType = [string]$evt.Properties[4].Value
                    $initiatedBy  = [string]$evt.Properties[6].Value
                    $reasonCode   = [string]$evt.Properties[2].Value
                    $comment      = [string]$evt.Properties[5].Value
                    $reasonText   = if (-not [string]::IsNullOrWhiteSpace($comment)) { "$reasonCode ($comment)" } else { $reasonCode }
                }
            } catch {
                Write-Log "Could not read Event 1074 details: $($_.Exception.Message)" "WARN"
            }

            # Skip planned reboots unless $AlertOnServerRestart is enabled
            if (($shutdownType -match "restart") -and (-not $AlertOnServerRestart)) {
                Write-Log "Event 1074 is a '$shutdownType' initiated by $initiatedBy (AlertOnServerRestart=false). Skipping alert."
                return
            }
        } else {
            $shutdownType = "power off (SIMULATED TEST)"
            $initiatedBy  = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
            $reasonText   = "Manual test via -Simulate"
        }

        if ($state.ContainsKey($stateKey)) {
            Write-Log "Open shutdown ticket #$($state[$stateKey].TicketId) already recorded for $hostname. Skipping duplicate." "WARN"
            return
        }

        # Use tighter timeouts during real OS shutdown so calls finish before Windows cuts networking
        $apiTimeout = if ($Simulate) { 30 } else { 10 }
        $smtpMs     = if ($Simulate) { 30000 } else { 10000 }

        $subject = "ALARM: $projectPrefix$hostname - Server Down / Shutdown ($MEPriorityCrit) - OCI"
        $desc = @"
${projectDescLine}Server Name: $hostname
IP Address: $privateIP
Alert Type: Server Down
Event: Server Shutdown ($shutdownType)
Initiated By: $initiatedBy
Reason: $reasonText
Detection Time: $timestamp

Automated alert generated by ServerStatusAlert.ps1 on OCI Windows Server.
"@

        $ticketId = New-METicket -Subject $subject -Description $desc -Priority $MEPriorityCrit `
                                 -TargetHostName $hostname -TargetHostIP $privateIP -TimeoutSec $apiTimeout
        if (-not $ticketId) { return }

        # 1. First Response
        $holdComment = if (-not [string]::IsNullOrWhiteSpace($MEOnHoldComment)) { $MEOnHoldComment } else { "Working In_Progress" }
        Add-MENote -TicketId $ticketId -NoteText $holdComment -MarkFirstResponse $true -TimeoutSec $apiTimeout | Out-Null

        # 2. Move to On Hold with comment "Working In_Progress" (stop here — team resolves and closes manually)
        Set-METicketOnHold -TicketId $ticketId -Comment $holdComment -TimeoutSec $apiTimeout | Out-Null

        # 3. Save State immediately
        $state[$stateKey] = @{
            TicketId         = $ticketId
            ProjectName      = $effProject
            Metric           = "Server Shutdown"
            AlertType        = "Server Down"
            ShutdownType     = $shutdownType
            InitiatedBy      = $initiatedBy
            CreatedAt        = $timestamp
            Simulated        = [bool]$Simulate
            RecoveryNotified = $false
        }
        Save-JsonState -State $state -FilePath $ShutdownStateFile

        # 4. Send Outlook Alert Email using exact requested template
        $body = Format-AlertEmailBody `
            -ServerName $hostname `
            -IPAddress $privateIP `
            -AlertType "Server Down" `
            -Severity "Critical ($MEPriorityCrit)" `
            -CurrentValue "Shutdown ($shutdownType) - Initiated by $initiatedBy" `
            -Threshold "Server Running (Event ID 1074 detected)" `
            -DetectionTime $timestamp `
            -TicketId $ticketId `
            -Project $effProject
        Send-AlertEmail -Subject $subject -HtmlBody $body -TimeoutMs $smtpMs
        Write-Log "===== ServerStatusAlert (Shutdown) completed ====="
    }

    # ==========================================================================
    # STARTUP ACTION: Notify Back Online (Keep On Hold for Manual Closure)
    # ==========================================================================
    elseif ($Action -eq "Startup") {
        if (-not $state.ContainsKey($stateKey)) {
            Write-Log "ServerStatusAlert (Startup): No open shutdown ticket found for $hostname."
            return
        }

        Write-Log "===== ServerStatusAlert (Startup) started ====="
        $ticket   = $state[$stateKey]
        $ticketId = [string]$ticket.TicketId

        $bootTime = $timestamp
        try {
            $os = Get-CimInstance Win32_OperatingSystem
            $bootTime = $os.LastBootUpTime.ToString("yyyy-MM-dd HH:mm:ss")
        } catch {}

        if ($AutoCloseOnRecovery) {
            $resText = "Automated resolution: Server $hostname ($privateIP) is back online as of $timestamp (OS Last Boot: $bootTime). Auto-resolving and closing shutdown ticket."
            Add-MENote -TicketId $ticketId -NoteText $resText -MarkFirstResponse $false | Out-Null

            $closedOk = Close-METicket -TicketId $ticketId -ResolutionText $resText
            if ($closedOk) {
                $state.Remove($stateKey)
                Save-JsonState -State $state -FilePath $ShutdownStateFile

                $subj = "RESOLVED: $projectPrefix$hostname - Server Back Online - Ticket #$ticketId - OCI"
                $body = Format-RecoveryEmailBody -ServerName $hostname -IPAddress $privateIP -AlertType "Server Down" `
                            -CurrentValue "Online (OS Boot: $bootTime)" -Threshold "Server Running" `
                            -RecoveryTime $timestamp -TicketId $ticketId -AutoClosed $true -Project $effProject
                Send-AlertEmail -Subject $subj -HtmlBody $body
            }
        }
        else {
            # Manual resolution & closure mode: do NOT auto-resolve or auto-close
            if (-not $ticket.RecoveryNotified) {
                Write-Log "Server $hostname is back online. Leaving Ticket #$ticketId On Hold for manual resolution & closure."
                $infoNote = "Automated status update: ${projectPrefix}Server $hostname ($privateIP) is back online as of $timestamp (OS Last Boot: $bootTime). Ticket remains On Hold for manual root-cause description, resolution notes, and closure."
                Add-MENote -TicketId $ticketId -NoteText $infoNote -MarkFirstResponse $false | Out-Null

                $state[$stateKey].RecoveryNotified = $true
                $state[$stateKey].RecoveredAt      = $timestamp
                Save-JsonState -State $state -FilePath $ShutdownStateFile

                $subj = "RECOVERED (Manual Closure Pending): $projectPrefix$hostname - Server Back Online - Ticket #$ticketId - OCI"
                $body = Format-RecoveryEmailBody -ServerName $hostname -IPAddress $privateIP -AlertType "Server Down" `
                            -CurrentValue "Online (OS Boot: $bootTime)" -Threshold "Server Running" `
                            -RecoveryTime $timestamp -TicketId $ticketId -AutoClosed $false -Project $effProject
                Send-AlertEmail -Subject $subj -HtmlBody $body
            } else {
                Write-Log "Startup recovery notification already sent for Ticket #$ticketId (awaiting manual closure in ManageEngine)."
            }
        }
        Write-Log "===== ServerStatusAlert (Startup) completed ====="
    }
}
catch {
    Write-Log "ServerStatusAlert ($Action) ERROR: $($_.Exception.Message)" "ERROR"
    exit 1
}
