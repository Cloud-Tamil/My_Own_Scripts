# ==============================================================================
# ResourceMonitorConfig.ps1
# Self-contained configuration (State and Secrets live under BaseDir; no log files stored on disk)
# ==============================================================================

# Resolve single root directory (parent of \Config)
$BaseDir    = Split-Path -Path $PSScriptRoot -Parent
$ScriptsDir = Join-Path $BaseDir "Scripts"
$StateDir   = Join-Path $BaseDir "State"
$SecretsDir = Join-Path $BaseDir "Secrets"

foreach ($dir in @($ScriptsDir, $StateDir, $SecretsDir)) {
    if (-not (Test-Path $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
}

# ---------- Project Identification ----------
$ProjectName         = "J&B"   # Shown in all alert/recovery emails, subjects, and ManageEngine tickets (leave "" to omit)

# ---------- Thresholds ----------
$DiskFreeThresholdGB = 2      # Critical alert when Free Space < 2 GB
$CpuWarningPercent   = 80     # P3 Warning when CPU >= 80%
$CpuCriticalPercent  = 90     # P2 Critical when CPU >= 90%
$MemWarningPercent   = 80     # P3 Warning when Memory >= 80%
$MemCriticalPercent  = 90     # P2 Critical when Memory >= 90%

# ---------- Email Alert Configuration (Notification Only - Not Ticket Creation) ----------
$EnableEmailAlerts = $true
$SmtpServer        = "smtp.office365.com"
$SmtpPort          = 587
$MailFrom          = "tamilselvan.m@3i-infotech.com"    # Authenticated Office 365 mailbox
$MailTo            = "gcc.cloudadmins@3i-infotech.com"   # Alert recipient (supports comma-separated list)
$MailCc            = "shankar.ananth@3i-infotech.com"                                 # Optional CC recipient(s)
$SmtpUser          = "tamilselvan.m@3i-infotech.com"

# ---------- ManageEngine ServiceDesk Plus (SDP / SDP MSP) API v3 ----------
$MEServerURL       = "https://iassure.3i-infotech.com"
$MEAccount         = "J&B Medical"                      # SDP MSP Account name (tickets are restricted strictly to this Account)
$MEAccountId       = ""                                 # Optional: exact SDP MSP numeric Account ID (auto-resolved from $MEAccount)
$MERequesterEmail  = "tamilselvan.m@3i-infotech.com"   # Auto-resolved to SDP user ID; falls back if not found
$MERequesterName   = "Tamilselvan.M"                                 # Optional: exact SDP Requester display name (overrides email lookup)
$MERequesterId     = ""                                 # Optional: exact SDP numeric Requester ID (highest priority)

# Template & Field Mappings (must match exact names in your SDP portal; leave "" to omit)
$METemplate        = "Cloud Incident Template"
$MERequestType     = "Incident"
$MEMode            = "E-Mail"
$MECategory        = "Cloud Monitoring"
$MESubCategory     = "Others"
$MEItem            = "Others"
$MEGroup           = "Cloud"
$MESite            = "Common Site"

# Priority Names
$MEPriorityWarn    = "P3"
$MEPriorityCrit    = "P2"

# Status Names & On-Hold Comment
$MEStatusOpen      = "Open"
$MEStatusOnHold    = "Onhold"                # ManageEngine SDP default ("Onhold"); auto-resolved via API if named On-Hold / On Hold
$MEStatusOnHoldId  = ""                      # Optional: exact SDP numeric Status ID for On-Hold (highest priority if set)
$MEOnHoldComment   = "Working In_Progress"   # Status change comment & first response note when moved to On Hold
$MEStatusResolved  = "Resolved"
$MEStatusClosed    = "Closed"
$MEClosureCode     = "Success"    # Leave "" if your SDP instance has no mandatory closure code

# Optional UDF field keys for Host IP / Host Name (e.g. "udf_char1", "udf_char2")
$MEUdfHostIpKey    = ""
$MEUdfHostNameKey  = ""

# ---------- Ticket Lifecycle & Server Shutdown Settings ----------
$AutoCloseOnRecovery   = $false   # $false = stop at First Response + On Hold (team resolves & closes manually); $true = auto-resolve & close
$AlertOnServerRestart  = $false   # $false = alert on shutdown/power-off only; $true = also alert on restart
$DownFailureThreshold  = 2        # Consecutive failed checks before Watch-ServerUptime.ps1 creates a P1 ticket

# Target Windows servers monitored externally by Scripts\Watch-ServerUptime.ps1
# (Run Watch-ServerUptime.ps1 on a separate always-on VM to catch hard power-offs / crashes)
$MonitoredServers = @(
    # @{ Name = "WIN-APP-01"; IP = "10.0.1.10"; Port = 3389 }
    # @{ Name = "WIN-DB-01";  IP = "10.0.1.11"; Port = 3389 }
)

# ---------- File Paths (All inside single BaseDir) ----------
$TicketStateFile   = Join-Path $StateDir   "resource_state.json"
$ShutdownStateFile = Join-Path $StateDir   "shutdown_state.json"
$UptimeStateFile   = Join-Path $StateDir   "uptime_state.json"
$LockFile          = Join-Path $StateDir   "resourcemonitor.lock"
$UptimeLockFile    = Join-Path $StateDir   "uptimewatcher.lock"
$SecretsFile       = Join-Path $SecretsDir "secrets.clixml"

# ---------- Load Credentials ----------
# Recommended: Run Migrate-And-Setup.ps1 to store encrypted credentials in Secrets\secrets.clixml,
# or set the ME_API_KEY and SMTP_APP_PASSWORD environment variables on the server.
# Optional local fallback (keep empty in shared/source copies; only fill locally on the server):
$LocalMEApiKey        = ""   # <-- Or set $env:ME_API_KEY / Secrets\secrets.clixml
$LocalSmtpAppPassword = ""   # <-- Or set $env:SMTP_APP_PASSWORD / Secrets\secrets.clixml

$SecretsJsonFile = Join-Path $SecretsDir "secrets.json"
$AesKeyFile      = Join-Path $SecretsDir "aes.key"

$MEApiKey       = $env:ME_API_KEY
$SmtpPassSecure = $null

# 1. Preferred: AES-256 encrypted secrets.json (works under both interactive Admin and SYSTEM Scheduled Task)
if ((Test-Path $SecretsJsonFile) -and (Test-Path $AesKeyFile)) {
    try {
        $aesKey = [System.IO.File]::ReadAllBytes($AesKeyFile)
        $secObj = Get-Content -Path $SecretsJsonFile -Raw -Encoding UTF8 | ConvertFrom-Json
        if (-not [string]::IsNullOrWhiteSpace($secObj.MEApiKey)) {
            $secKey = ConvertTo-SecureString -String $secObj.MEApiKey -Key $aesKey
            $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secKey)
            try { $MEApiKey = [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr) }
            finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
        }
        if (-not [string]::IsNullOrWhiteSpace($secObj.SmtpPass)) {
            $SmtpPassSecure = ConvertTo-SecureString -String $secObj.SmtpPass -Key $aesKey
        }
    } catch {
        Write-Warning "Failed to decrypt ${SecretsJsonFile}: $($_.Exception.Message)"
    }
}
# 2. Backward-compatible DPAPI secrets.clixml
elseif (Test-Path $SecretsFile) {
    try {
        $secrets = Import-Clixml -Path $SecretsFile
        if ($secrets.MEApiKey -and $secrets.MEApiKey.Length -gt 0) {
            $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secrets.MEApiKey)
            try { $MEApiKey = [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr) }
            finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
        }
        if ($secrets.SmtpPass -and $secrets.SmtpPass.Length -gt 0) {
            $SmtpPassSecure = $secrets.SmtpPass
        }
    } catch {
        Write-Warning "Failed to load ${SecretsFile}: $($_.Exception.Message)"
    }
}

if ([string]::IsNullOrWhiteSpace($MEApiKey) -and -not [string]::IsNullOrWhiteSpace($LocalMEApiKey)) {
    $MEApiKey = $LocalMEApiKey
}

if ($null -eq $SmtpPassSecure) {
    if (-not [string]::IsNullOrWhiteSpace($env:SMTP_APP_PASSWORD)) {
        $SmtpPassSecure = ConvertTo-SecureString $env:SMTP_APP_PASSWORD -AsPlainText -Force
    } elseif (-not [string]::IsNullOrWhiteSpace($LocalSmtpAppPassword)) {
        $SmtpPassSecure = ConvertTo-SecureString $LocalSmtpAppPassword -AsPlainText -Force
    }
}

