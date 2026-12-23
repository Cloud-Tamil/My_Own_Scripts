# ==============================================================================
# MonitorCommon.ps1
# Shared logging, PS 5.1 JSON state, Outlook SMTP, and ManageEngine SDP v3 API
# helpers used by ResourceMonitor.ps1, ServerStatusAlert.ps1, and Watch-ServerUptime.ps1
# ==============================================================================

# Enforce TLS 1.2 (required on Windows Server / PowerShell 5.1)
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Add-Type -AssemblyName System.Web

# ---- Console Output Only (No Log Files Stored on Disk) ----
function Write-Log {
    param(
        [string]$Message,
        [ValidateSet("INFO", "WARN", "ERROR")][string]$Level = "INFO"
    )
    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    Write-Host "$ts [$Level] $Message"
}

# ---- Server Metadata ----
function Get-LocalServerMetadata {
    $hostName = $env:COMPUTERNAME
    $privIP = (Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue | Where-Object {
        $_.IPAddress -notlike '169.254.*' -and
        $_.IPAddress -ne '127.0.0.1' -and
        $_.InterfaceAlias -notlike '*Loopback*' -and
        $_.AddressState -eq 'Preferred'
    } | Select-Object -First 1 -ExpandProperty IPAddress)
    if (-not $privIP) { $privIP = "Unavailable" }

    try {
        $istTz = [System.TimeZoneInfo]::FindSystemTimeZoneById("India Standard Time")
        $ts = [System.TimeZoneInfo]::ConvertTimeFromUtc((Get-Date).ToUniversalTime(), $istTz).ToString("yyyy-MM-dd HH:mm:ss 'IST'")
    } catch {
        $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    }

    return @{
        Hostname  = $hostName
        PrivateIP = $privIP
        Timestamp = $ts
    }
}

# ==============================================================================
# PS 5.1-Compatible JSON <-> Hashtable State Helpers
# ==============================================================================
function ConvertTo-Hashtable {
    param([Parameter(ValueFromPipeline)]$InputObject)
    process {
        if ($null -eq $InputObject) { return $null }
        if ($InputObject -is [System.Management.Automation.PSCustomObject]) {
            $hash = @{}
            foreach ($prop in $InputObject.PSObject.Properties) {
                $hash[$prop.Name] = ConvertTo-Hashtable $prop.Value
            }
            return $hash
        }
        if ($InputObject -is [System.Collections.IDictionary]) {
            $hash = @{}
            foreach ($k in $InputObject.Keys) {
                $hash[$k] = ConvertTo-Hashtable $InputObject[$k]
            }
            return $hash
        }
        if ($InputObject -is [System.Collections.IEnumerable] -and $InputObject -isnot [string]) {
            return ,@(foreach ($item in $InputObject) { ConvertTo-Hashtable $item })
        }
        return $InputObject
    }
}

function Get-JsonState {
    param([string]$FilePath)
    if (Test-Path $FilePath) {
        try {
            $raw = Get-Content -Path $FilePath -Raw -Encoding UTF8
            if (-not [string]::IsNullOrWhiteSpace($raw)) {
                $parsed = $raw | ConvertFrom-Json | ConvertTo-Hashtable
                if ($parsed -is [hashtable]) { return $parsed }
            }
        } catch {
            Write-Log "Failed to parse state file ($FilePath): $($_.Exception.Message)" "ERROR"
        }
    }
    return @{}
}

function Save-JsonState {
    param(
        [hashtable]$State,
        [string]$FilePath
    )
    $tmpFile = "$FilePath.$PID.tmp"
    $State | ConvertTo-Json -Depth 6 | Set-Content -Path $tmpFile -Encoding UTF8 -Force
    Move-Item -Path $tmpFile -Destination $FilePath -Force
}

# ==============================================================================
# Email Notification Helper (Informational Only)
# ==============================================================================
function Send-AlertEmail {
    param(
        [string]$Subject,
        [string]$HtmlBody,
        [int]$TimeoutMs = 30000
    )

    if (-not $EnableEmailAlerts) { return }
    if (-not $SmtpPassSecure) {
        Write-Log "SMTP password not configured; skipping email notification." "WARN"
        return
    }

    # Resolve sender/recipient cleanly (also supports legacy $from / $to / $cc variable names)
    $effectiveFrom = $null
    if (-not [string]::IsNullOrWhiteSpace($MailFrom)) {
        $effectiveFrom = $MailFrom
    } elseif (-not [string]::IsNullOrWhiteSpace($from)) {
        $effectiveFrom = $from
    } else {
        $effectiveFrom = $SmtpUser
    }

    $rawTo = $null
    if ($null -ne $MailTo -and -not [string]::IsNullOrWhiteSpace(($MailTo -join ','))) {
        $rawTo = $MailTo
    } elseif ($null -ne $to -and -not [string]::IsNullOrWhiteSpace(($to -join ','))) {
        $rawTo = $to
    } else {
        $rawTo = $MERequesterEmail
    }

    $rawCc = $null
    if ($null -ne $MailCc -and -not [string]::IsNullOrWhiteSpace(($MailCc -join ','))) {
        $rawCc = $MailCc
    } elseif ($null -ne $cc -and -not [string]::IsNullOrWhiteSpace(($cc -join ','))) {
        $rawCc = $cc
    }

    if ([string]::IsNullOrWhiteSpace($effectiveFrom)) {
        Write-Log "EMAIL FAILED: `$MailFrom is empty in ResourceMonitorConfig.ps1." "WARN"
        return
    }

    $toList = @(
        ($rawTo -join ',') -split '[,;]' |
        ForEach-Object { $_.Trim() } |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    )
    if ($toList.Count -eq 0) {
        Write-Log "EMAIL FAILED: `$MailTo is empty or null in ResourceMonitorConfig.ps1." "WARN"
        return
    }

    $ccList = @()
    if ($null -ne $rawCc) {
        $ccList = @(
            ($rawCc -join ',') -split '[,;]' |
            ForEach-Object { $_.Trim() } |
            Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
        )
    }

    $effectiveSmtpUser = if (-not [string]::IsNullOrWhiteSpace($SmtpUser)) { $SmtpUser.Trim() } else { $effectiveFrom.Trim() }

    $message = $null
    $smtp = $null
    try {
        $message = New-Object System.Net.Mail.MailMessage
        $message.From = New-Object System.Net.Mail.MailAddress($effectiveFrom.Trim())

        foreach ($addr in $toList) {
            $message.To.Add((New-Object System.Net.Mail.MailAddress($addr)))
        }
        foreach ($addr in $ccList) {
            $message.CC.Add((New-Object System.Net.Mail.MailAddress($addr)))
        }

        $message.Subject    = $Subject
        $message.Body       = $HtmlBody
        $message.IsBodyHtml = $true

        $smtp = New-Object System.Net.Mail.SmtpClient($SmtpServer, $SmtpPort)
        $smtp.EnableSsl   = $true
        $smtp.Timeout     = $TimeoutMs
        $smtp.Credentials = New-Object System.Net.NetworkCredential($effectiveSmtpUser, $SmtpPassSecure)
        $smtp.Send($message)
        Write-Log "Notification email sent to $($toList -join ', ') | $Subject"
    } catch {
        $inner = if ($_.Exception.InnerException) { " | Inner: $($_.Exception.InnerException.Message)" } else { "" }
        Write-Log "EMAIL FAILED: $($_.Exception.Message)$inner" "WARN"
    } finally {
        if ($message) { $message.Dispose() }
        if ($smtp)    { $smtp.Dispose() }
    }
}

function Get-EffectiveProjectName {
    param([string]$Override = "")
    if (-not [string]::IsNullOrWhiteSpace($Override)) { return $Override.Trim() }
    if (-not [string]::IsNullOrWhiteSpace($ProjectName)) { return $ProjectName.Trim() }
    return ""
}

function Format-AlertEmailBody {
    param(
        [string]$ServerName,
        [string]$IPAddress,
        [string]$AlertType,
        [string]$Severity,
        [string]$CurrentValue,
        [string]$Threshold,
        [string]$DetectionTime,
        [string]$TicketId = "",
        [string]$Project = ""
    )

    $effProj = Get-EffectiveProjectName -Override $Project
    $eServer = [System.Web.HttpUtility]::HtmlEncode($ServerName)
    $eIp     = [System.Web.HttpUtility]::HtmlEncode($IPAddress)
    $eType   = [System.Web.HttpUtility]::HtmlEncode($AlertType)
    $eSev    = [System.Web.HttpUtility]::HtmlEncode($Severity)
    $eVal    = [System.Web.HttpUtility]::HtmlEncode($CurrentValue)
    $eThresh = [System.Web.HttpUtility]::HtmlEncode($Threshold)
    $eTime   = [System.Web.HttpUtility]::HtmlEncode($DetectionTime)

    $introProject = ""
    $projectLine  = ""
    if (-not [string]::IsNullOrWhiteSpace($effProj)) {
        $eProj = [System.Web.HttpUtility]::HtmlEncode($effProj)
        $introProject = " for project <b>$eProj</b>"
        $projectLine  = "<li><b>Project Name:</b> $eProj</li>"
    }

    $ticketLine = ""
    if (-not [string]::IsNullOrWhiteSpace($TicketId)) {
        $eTicket = [System.Web.HttpUtility]::HtmlEncode($TicketId)
        $ticketLine = "<li><b>ManageEngine Ticket:</b> #$eTicket (First Response Added &amp; On Hold)</li>"
    }

    return @"
<html>
<body style="font-family:Arial,sans-serif;font-size:14px;color:#222222;line-height:1.5;">
<p>Dear Team,</p>

<p>The monitoring system has detected a <b>$eType</b> alert on the server$introProject.</p>

<p><b>Alert Details:</b></p>
<ul>
$projectLine
<li><b>Server Name:</b> $eServer</li>
<li><b>IP Address:</b> $eIp</li>
<li><b>Alert Type:</b> $eType</li>
<li><b>Severity:</b> $eSev</li>
<li><b>Current Value:</b> $eVal</li>
<li><b>Threshold:</b> $eThresh</li>
<li><b>Detection Time:</b> $eTime</li>
$ticketLine
</ul>

<p>Please investigate the issue and take the necessary action.</p>
</body>
</html>
"@
}

function Format-RecoveryEmailBody {
    param(
        [string]$ServerName,
        [string]$IPAddress,
        [string]$AlertType,
        [string]$CurrentValue,
        [string]$Threshold,
        [string]$RecoveryTime,
        [string]$TicketId,
        [bool]$AutoClosed = $false,
        [string]$Project = ""
    )

    $effProj = Get-EffectiveProjectName -Override $Project
    $eServer = [System.Web.HttpUtility]::HtmlEncode($ServerName)
    $eIp     = [System.Web.HttpUtility]::HtmlEncode($IPAddress)
    $eType   = [System.Web.HttpUtility]::HtmlEncode($AlertType)
    $eVal    = [System.Web.HttpUtility]::HtmlEncode($CurrentValue)
    $eThresh = [System.Web.HttpUtility]::HtmlEncode($Threshold)
    $eTime   = [System.Web.HttpUtility]::HtmlEncode($RecoveryTime)
    $eTicket = [System.Web.HttpUtility]::HtmlEncode($TicketId)

    $introProject = ""
    $projectLine  = ""
    if (-not [string]::IsNullOrWhiteSpace($effProj)) {
        $eProj = [System.Web.HttpUtility]::HtmlEncode($effProj)
        $introProject = " for project <b>$eProj</b>"
        $projectLine  = "<li><b>Project Name:</b> $eProj</li>"
    }

    $statusNote = if ($AutoClosed) {
        "#$eTicket (Resolved &amp; Closed)"
    } else {
        "#$eTicket (Remains On Hold - Ready for manual resolution notes and closure)"
    }
    $closingLine = if ($AutoClosed) {
        "The ticket has been automatically resolved and closed."
    } else {
        "The ticket remains On Hold so you can add root-cause descriptions, resolution comments, and close it manually in ManageEngine."
    }

    return @"
<html>
<body style="font-family:Arial,sans-serif;font-size:14px;color:#222222;line-height:1.5;">
<p>Dear Team,</p>

<p>The previously detected alert on the server$introProject has returned to a normal state.</p>

<p><b>Recovery Details:</b></p>
<ul>
$projectLine
<li><b>Server Name:</b> $eServer</li>
<li><b>IP Address:</b> $eIp</li>
<li><b>Alert Type:</b> $eType</li>
<li><b>Current Value:</b> $eVal</li>
<li><b>Threshold:</b> $eThresh</li>
<li><b>Recovery Time:</b> $eTime</li>
<li><b>ManageEngine Ticket:</b> $statusNote</li>
</ul>

<p>$closingLine</p>
</body>
</html>
"@
}

# ==============================================================================
# ManageEngine ServiceDesk Plus (SDP) API v3 Functions
# ==============================================================================
function Test-MEResponseSuccess {
    param($Response)
    if ($null -eq $Response) { return $false }
    if ($null -eq $Response.response_status) { return $true }
    $statuses = @($Response.response_status)
    foreach ($st in $statuses) {
        if ($null -ne $st -and $st.status_code -ne 2000 -and $st.status -ne "success") {
            return $false
        }
    }
    return $true
}

$script:LastMEApiError         = ""
$script:ResolvedMERequester    = $null
$script:ResolvedMEAccount      = $null
$script:MEStatusList           = $null
$script:MEStatusListFetched    = $false
$script:ResolvedMEOnHoldStatus = $null

function Invoke-MEApi {
    param(
        [ValidateSet("GET", "POST", "PUT", "DELETE")][string]$Method,
        [string]$Endpoint,
        [hashtable]$Payload = $null,
        [int]$TimeoutSec = 30,
        [bool]$SuppressErrorLog = $false
    )
    $script:LastMEApiError = ""
    $cleanUrl = $MEServerURL.TrimEnd('/')
    $uri = "$cleanUrl/api/v3/$Endpoint"

    $headers = @{
        "TECHNICIAN_KEY" = $MEApiKey
        "Accept"         = "application/vnd.manageengine.sdp.v3+json"
    }

    $invokeParams = @{
        Uri             = $uri
        Method          = $Method
        Headers         = $headers
        UseBasicParsing = $true
        TimeoutSec      = $TimeoutSec
        ErrorAction     = "Stop"
    }

    if ($Payload) {
        $json = $Payload | ConvertTo-Json -Depth 10 -Compress
        $encoded = [System.Web.HttpUtility]::UrlEncode($json)
        if ($Method -eq "GET") {
            $invokeParams.Uri = "${uri}?input_data=${encoded}"
        } else {
            $invokeParams.ContentType = "application/x-www-form-urlencoded; charset=UTF-8"
            $invokeParams.Body = "input_data=$encoded"
        }
    }

    try {
        $resp = Invoke-RestMethod @invokeParams
        if (-not (Test-MEResponseSuccess -Response $resp)) {
            $detail = ($resp.response_status | ConvertTo-Json -Compress)
            $script:LastMEApiError = $detail
            if (-not $SuppressErrorLog) {
                Write-Log "ME API non-success ($Method $Endpoint): $detail" "ERROR"
            }
            return $null
        }
        return $resp
    } catch {
        $errBody = ""
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
            $errBody = $_.ErrorDetails.Message
        } elseif ($_.Exception.Response) {
            try {
                $reader = New-Object System.IO.StreamReader($_.Exception.Response.GetResponseStream())
                $errBody = $reader.ReadToEnd()
                $reader.Close()
            } catch {}
        }
        $script:LastMEApiError = $errBody
        if (-not $SuppressErrorLog) {
            Write-Log "ME API ERROR ($Method $Endpoint): $($_.Exception.Message) | $errBody" "ERROR"
        }
        return $null
    }
}

function Resolve-MEAccount {
    param(
        [int]$TimeoutSec = 15
    )

    if ($null -ne $script:ResolvedMEAccount) {
        return $script:ResolvedMEAccount
    }

    # 1. Explicit numeric SDP MSP Account ID (highest priority)
    if (-not [string]::IsNullOrWhiteSpace($MEAccountId)) {
        $script:ResolvedMEAccount = @{ id = $MEAccountId.Trim() }
        return $script:ResolvedMEAccount
    }

    # 2. Explicit SDP MSP Account Name (e.g. "J&B Medical") -> resolve exact Account ID from /api/v3/accounts
    if (-not [string]::IsNullOrWhiteSpace($MEAccount)) {
        $targetAcct = $MEAccount.Trim()

        $queries = @(
            @{
                list_info = @{
                    row_count       = 25
                    search_criteria = @{
                        field     = "name"
                        condition = "contains"
                        value     = $targetAcct
                    }
                }
            },
            @{
                list_info = @{
                    row_count     = 25
                    search_fields = @{ name = $targetAcct }
                }
            }
        )

        foreach ($q in $queries) {
            $lookup = Invoke-MEApi -Method GET -Endpoint "accounts" -Payload $q -TimeoutSec $TimeoutSec -SuppressErrorLog $true
            if ($lookup -and $lookup.accounts) {
                $accts = @($lookup.accounts)
                $match = $accts | Where-Object { $_.name -and ($_.name.Trim().ToLower() -eq $targetAcct.ToLower()) } | Select-Object -First 1
                if (-not $match) {
                    $match = $accts | Where-Object { $_.name -and ($_.name -like "*$targetAcct*") } | Select-Object -First 1
                }
                if ($match -and $match.id) {
                    Write-Log "Resolved SDP MSP Account '$targetAcct' -> '$($match.name)' (ID $($match.id))"
                    $script:ResolvedMEAccount = @{ id = [string]$match.id; name = [string]$match.name }
                    return $script:ResolvedMEAccount
                }
            }
        }

        # Fallback: pass configured Account name directly (never another customer's account)
        $script:ResolvedMEAccount = @{ name = $targetAcct }
        return $script:ResolvedMEAccount
    }

    return $null
}

function Resolve-MERequester {
    param(
        [int]$TimeoutSec = 15,
        [hashtable]$AccountObj = $null
    )

    if ($null -ne $script:ResolvedMERequester) {
        return $script:ResolvedMERequester
    }

    if ($null -eq $AccountObj) {
        $AccountObj = Resolve-MEAccount -TimeoutSec $TimeoutSec
    }

    # 1. Explicit numeric SDP Requester ID (most reliable)
    if (-not [string]::IsNullOrWhiteSpace($MERequesterId)) {
        $script:ResolvedMERequester = @{ id = $MERequesterId.Trim() }
        return $script:ResolvedMERequester
    }

    # 2. Explicit SDP Requester Display Name
    if (-not [string]::IsNullOrWhiteSpace($MERequesterName)) {
        $script:ResolvedMERequester = @{ name = $MERequesterName.Trim() }
        return $script:ResolvedMERequester
    }

    # 3. Look up numeric user ID from SDP by email_id, strictly scoped to the configured MSP Account
    if (-not [string]::IsNullOrWhiteSpace($MERequesterEmail)) {
        $targetEmail = $MERequesterEmail.Trim()
        $acctIdFilter   = if ($AccountObj -and $AccountObj.ContainsKey("id")) { [string]$AccountObj["id"] } else { $null }
        $acctNameFilter = if ($AccountObj -and $AccountObj.ContainsKey("name")) { [string]$AccountObj["name"] } elseif (-not [string]::IsNullOrWhiteSpace($MEAccount)) { $MEAccount.Trim() } else { $null }

        $searchPayload = @{
            list_info = @{
                row_count     = 50
                search_fields = @{ email_id = $targetEmail }
            }
        }

        foreach ($ep in @("users", "requesters")) {
            $lookup = Invoke-MEApi -Method GET -Endpoint $ep -Payload $searchPayload -TimeoutSec $TimeoutSec -SuppressErrorLog $true
            if ($lookup -and $lookup.$ep) {
                $items = @($lookup.$ep) | Where-Object { $_.email_id -and ($_.email_id.Trim().ToLower() -eq $targetEmail.ToLower()) }

                # Strictly filter to the target MSP Account if an Account is configured
                if ($acctIdFilter -or $acctNameFilter) {
                    $acctMatches = @($items | Where-Object {
                        $_.account -and (
                            ($acctIdFilter -and ([string]$_.account.id -eq $acctIdFilter)) -or
                            ($acctNameFilter -and $_.account.name -and ($_.account.name -like "*$acctNameFilter*"))
                        )
                    })
                    if ($acctMatches.Count -gt 0) {
                        $match = $acctMatches[0]
                        Write-Log "Resolved SDP requester '$targetEmail' in Account '$($match.account.name)' via /$ep -> ID $($match.id) ($($match.name))"
                        $script:ResolvedMERequester = @{ id = [string]$match.id }
                        return $script:ResolvedMERequester
                    }
                } else {
                    $match = $items | Select-Object -First 1
                    if ($match -and $match.id) {
                        Write-Log "Resolved SDP requester '$targetEmail' via /$ep -> ID $($match.id) ($($match.name))"
                        $script:ResolvedMERequester = @{ id = [string]$match.id }
                        return $script:ResolvedMERequester
                    }
                }
            }
        }

        $script:ResolvedMERequester = @{ email_id = $targetEmail }
        return $script:ResolvedMERequester
    }

    return $null
}

function New-METicket {
    param(
        [string]$Subject,
        [string]$Description,
        [string]$Priority,
        [string]$TargetHostName = $env:COMPUTERNAME,
        [string]$TargetHostIP   = "Unavailable",
        [int]$TimeoutSec        = 30
    )

    $accountObj   = Resolve-MEAccount -TimeoutSec ([math]::Min($TimeoutSec, 15))
    $requesterObj = Resolve-MERequester -TimeoutSec ([math]::Min($TimeoutSec, 15)) -AccountObj $accountObj

    # Pass clean single-key account object (id preferred) so SDP MSP never sees conflicting keys
    $cleanAccountObj = $null
    if ($null -ne $accountObj) {
        if ($accountObj.ContainsKey("id")) {
            $cleanAccountObj = @{ id = $accountObj["id"] }
        } elseif ($accountObj.ContainsKey("name")) {
            $cleanAccountObj = @{ name = $accountObj["name"] }
        }
    }

    # Technician omitted so SDP leaves it as "Not Specified" in the Cloud group
    $reqObj = @{
        subject     = $Subject
        description = $Description
        status      = @{ name = $MEStatusOpen }
        priority    = @{ name = $Priority }
    }
    if ($null -ne $cleanAccountObj) { $reqObj["account"]   = $cleanAccountObj }
    if ($null -ne $requesterObj)    { $reqObj["requester"] = $requesterObj }

    if (-not [string]::IsNullOrWhiteSpace($METemplate))    { $reqObj["template"]     = @{ name = $METemplate } }
    if (-not [string]::IsNullOrWhiteSpace($MERequestType)) { $reqObj["request_type"] = @{ name = $MERequestType } }
    if (-not [string]::IsNullOrWhiteSpace($MEMode))        { $reqObj["mode"]         = @{ name = $MEMode } }
    if (-not [string]::IsNullOrWhiteSpace($MECategory))    { $reqObj["category"]     = @{ name = $MECategory } }
    if (-not [string]::IsNullOrWhiteSpace($MESubCategory)) { $reqObj["subcategory"]  = @{ name = $MESubCategory } }
    if (-not [string]::IsNullOrWhiteSpace($MEItem))        { $reqObj["item"]         = @{ name = $MEItem } }
    if (-not [string]::IsNullOrWhiteSpace($MEGroup))       { $reqObj["group"]        = @{ name = $MEGroup } }
    if (-not [string]::IsNullOrWhiteSpace($MESite))        { $reqObj["site"]         = @{ name = $MESite } }

    if (-not [string]::IsNullOrWhiteSpace($MEUdfHostIpKey) -or -not [string]::IsNullOrWhiteSpace($MEUdfHostNameKey)) {
        $udf = @{}
        if (-not [string]::IsNullOrWhiteSpace($MEUdfHostIpKey))   { $udf[$MEUdfHostIpKey]   = $TargetHostIP }
        if (-not [string]::IsNullOrWhiteSpace($MEUdfHostNameKey)) { $udf[$MEUdfHostNameKey] = $TargetHostName }
        $reqObj["udf_fields"] = $udf
    }

    $resp = Invoke-MEApi -Method POST -Endpoint "requests" -Payload @{ request = $reqObj } -TimeoutSec $TimeoutSec

    # Resilient fallback for SDP / SDP MSP field-mapping validation errors (up to 4 adjustments)
    $attempt = 0
    while (-not $resp -and $attempt -lt 4 -and -not [string]::IsNullOrWhiteSpace($script:LastMEApiError)) {
        $attempt++
        $err = $script:LastMEApiError
        $adjusted = $false

        if ($err -match '"field"\s*:\s*"requester"') {
            if (-not [string]::IsNullOrWhiteSpace($MERequesterEmail) -and $reqObj.ContainsKey("requester") -and ($reqObj["requester"]["name"] -ne $MERequesterEmail.Trim())) {
                Write-Log "SDP rejected requester object; retrying with requester name '$MERequesterEmail'..." "WARN"
                $reqObj["requester"] = @{ name = $MERequesterEmail.Trim() }
                $adjusted = $true
            } elseif ($reqObj.ContainsKey("requester")) {
                Write-Log "SDP rejected requester '$MERequesterEmail'; retrying with default API-key requester. (Tip: set `$MERequesterName or `$MERequesterId in ResourceMonitorConfig.ps1.)" "WARN"
                $reqObj.Remove("requester")
                $script:ResolvedMERequester = $null
                $adjusted = $true
            }
        }
        elseif (($err -match '"field"\s*:\s*"(category|subcategory|item)"') -or ($err -match 'Account-Category Validation Failed')) {
            if ($reqObj.ContainsKey("category") -or $reqObj.ContainsKey("subcategory") -or $reqObj.ContainsKey("item")) {
                Write-Log "SDP MSP rejected category/subcategory/item for this Account ($err). Retrying without category/subcategory/item so template defaults apply. (Tip: run ResourceMonitor.ps1 -TestMode to see valid Account & Category values and set `$MEAccount / `$MECategory in ResourceMonitorConfig.ps1.)" "WARN"
                $reqObj.Remove("category")
                $reqObj.Remove("subcategory")
                $reqObj.Remove("item")
                $adjusted = $true
            }
        }
        elseif ($err -match '"field"\s*:\s*"site"') {
            if ($reqObj.ContainsKey("site")) {
                Write-Log "SDP rejected site '$MESite' for this Account; retrying without site." "WARN"
                $reqObj.Remove("site")
                $adjusted = $true
            }
        }
        elseif ($err -match '"field"\s*:\s*"group"') {
            if ($reqObj.ContainsKey("group")) {
                Write-Log "SDP rejected group '$MEGroup' for this Account; retrying without group." "WARN"
                $reqObj.Remove("group")
                $adjusted = $true
            }
        }
        elseif ($err -match '"field"\s*:\s*"template"') {
            if ($reqObj.ContainsKey("template")) {
                Write-Log "SDP rejected template '$METemplate' for this Account; retrying with default template." "WARN"
                $reqObj.Remove("template")
                $adjusted = $true
            }
        }

        if (-not $adjusted) { break }
        $resp = Invoke-MEApi -Method POST -Endpoint "requests" -Payload @{ request = $reqObj } -TimeoutSec $TimeoutSec
    }

    if ($resp -and $resp.request -and $resp.request.id) {
        Write-Log "Created ME Ticket #$($resp.request.id) [$Priority] - $Subject"
        return [string]$resp.request.id
    }
    Write-Log "Failed to create ME Ticket - $Subject" "ERROR"
    return $null
}

function Add-MENote {
    param(
        [string]$TicketId,
        [string]$NoteText,
        [bool]$MarkFirstResponse = $false,
        [int]$TimeoutSec         = 30
    )
    $payload = @{
        note = @{
            description            = $NoteText
            show_to_requester      = $MarkFirstResponse
            mark_first_response    = $MarkFirstResponse
            add_to_linked_requests = $false
        }
    }
    $resp = Invoke-MEApi -Method POST -Endpoint "requests/$TicketId/notes" -Payload $payload -TimeoutSec $TimeoutSec
    if (-not $resp -and $MarkFirstResponse) {
        $fallbackPayload = @{
            note = @{
                description            = $NoteText
                show_to_requester      = $true
                add_to_linked_requests = $false
            }
        }
        $resp = Invoke-MEApi -Method POST -Endpoint "requests/$TicketId/notes" -Payload $fallbackPayload -TimeoutSec $TimeoutSec
    }
    if ($resp) {
        $tag = if ($MarkFirstResponse) { "First response" } else { "Note" }
        Write-Log "$tag added to Ticket #$TicketId"
        return $true
    }
    return $false
}

function Get-MERequestStatuses {
    param(
        [int]$TimeoutSec = 15,
        [string]$TicketId = ""
    )

    if ($script:MEStatusListFetched -and $null -ne $script:MEStatusList -and $script:MEStatusList.Count -gt 0) {
        return $script:MEStatusList
    }

    $found = @()
    $attempts = @(
        @{ Endpoint = "request_statuses"; Payload = @{ list_info = @{ row_count = 100 } } },
        @{ Endpoint = "request_statuses"; Payload = $null }
    )
    if (-not [string]::IsNullOrWhiteSpace($TicketId)) {
        $attempts += @{ Endpoint = "requests/$TicketId/allowed_statuses"; Payload = $null }
    }

    foreach ($a in $attempts) {
        $resp = Invoke-MEApi -Method GET -Endpoint $a.Endpoint -Payload $a.Payload -TimeoutSec $TimeoutSec -SuppressErrorLog $true
        if ($resp) {
            if ($resp.request_statuses) {
                $found = @($resp.request_statuses)
            } elseif ($resp.allowed_statuses) {
                $found = @($resp.allowed_statuses)
            } elseif ($resp.statuses) {
                $found = @($resp.statuses)
            }
            if ($found.Count -gt 0) { break }
        }
    }

    $script:MEStatusListFetched = $true
    $script:MEStatusList = $found
    return $script:MEStatusList
}

function Resolve-MEOnHoldStatus {
    param(
        [int]$TimeoutSec = 15,
        [string]$TicketId = ""
    )

    if ($null -ne $script:ResolvedMEOnHoldStatus) {
        return $script:ResolvedMEOnHoldStatus
    }

    # 1. Explicit numeric SDP Status ID configured in ResourceMonitorConfig.ps1 (highest priority)
    if (-not [string]::IsNullOrWhiteSpace($MEStatusOnHoldId)) {
        $label = if (-not [string]::IsNullOrWhiteSpace($MEStatusOnHold)) { $MEStatusOnHold.Trim() } else { "ID $($MEStatusOnHoldId.Trim())" }
        $script:ResolvedMEOnHoldStatus = @{
            id      = $MEStatusOnHoldId.Trim()
            name    = $label
            Payload = @{ id = $MEStatusOnHoldId.Trim() }
            Label   = $label
        }
        return $script:ResolvedMEOnHoldStatus
    }

    # 2. Query ManageEngine SDP /api/v3/request_statuses to find the exact On-Hold status ID & Name
    $statuses = @(Get-MERequestStatuses -TimeoutSec $TimeoutSec -TicketId $TicketId)
    if ($statuses.Count -gt 0) {
        $target = if (-not [string]::IsNullOrWhiteSpace($MEStatusOnHold)) { $MEStatusOnHold.Trim() } else { "Onhold" }
        $normTarget = ($target -replace '[\s\-_]', '').ToLower()

        # Priority a: Exact case-insensitive match to configured $MEStatusOnHold
        $match = $statuses | Where-Object { $_.name -and ($_.name.Trim().ToLower() -eq $target.ToLower()) } | Select-Object -First 1

        # Priority b: Normalized match (treats "Onhold", "On-Hold", "On Hold", "On_Hold" as equivalent)
        if (-not $match) {
            $match = $statuses | Where-Object {
                $_.name -and ( (($_.name -replace '[\s\-_]', '').ToLower() -eq $normTarget) -or (($_.name -replace '[\s\-_]', '').ToLower() -eq "onhold") )
            } | Select-Object -First 1
        }

        # Priority c: SDP internal_name match (works even if admin renamed the display label)
        if (-not $match) {
            $match = $statuses | Where-Object {
                $_.internal_name -and ( ($_.internal_name -ieq "Onhold") -or ($_.internal_name -like "*hold*") )
            } | Select-Object -First 1
        }

        # Priority d: Any status containing "hold" (prefer stop_timer = true)
        if (-not $match) {
            $holdCandidates = @($statuses | Where-Object { $_.name -and ($_.name -like "*hold*") })
            if ($holdCandidates.Count -gt 0) {
                $match = $holdCandidates | Where-Object { $_.stop_timer -eq $true } | Select-Object -First 1
                if (-not $match) { $match = $holdCandidates[0] }
            }
        }

        if ($match) {
            $mName = if ($match.name) { [string]$match.name } else { $target }
            if ($match.id) {
                Write-Log "Resolved SDP On-Hold status -> '$mName' (ID $($match.id))"
                $script:ResolvedMEOnHoldStatus = @{
                    id      = [string]$match.id
                    name    = $mName
                    Payload = @{ id = [string]$match.id }
                    Label   = "$mName (ID $($match.id))"
                }
            } else {
                Write-Log "Resolved SDP On-Hold status -> '$mName'"
                $script:ResolvedMEOnHoldStatus = @{
                    name    = $mName
                    Payload = @{ name = $mName }
                    Label   = $mName
                }
            }
            return $script:ResolvedMEOnHoldStatus
        }
    }

    return $null
}

function Set-METicketOnHold {
    param(
        [string]$TicketId,
        [string]$Comment = "",
        [int]$TimeoutSec = 30
    )
    if ([string]::IsNullOrWhiteSpace($Comment)) {
        $Comment = if (-not [string]::IsNullOrWhiteSpace($MEOnHoldComment)) { $MEOnHoldComment } else { "Working In_Progress" }
    }

    $resolved = Resolve-MEOnHoldStatus -TimeoutSec ([math]::Min($TimeoutSec, 15)) -TicketId $TicketId

    # Build ordered list of candidate status payloads to try
    $candidates = @()
    $seenNames  = @{}

    if ($null -ne $resolved) {
        if ($resolved.ContainsKey("Payload")) {
            $candidates += @{ Payload = $resolved["Payload"]; Label = $resolved["Label"]; Name = $resolved["name"]; Id = $resolved["id"] }
        }
        if ($resolved.ContainsKey("name") -and -not [string]::IsNullOrWhiteSpace($resolved["name"])) {
            $n = $resolved["name"].Trim()
            if (-not ($resolved.ContainsKey("Payload") -and $resolved["Payload"].ContainsKey("name"))) {
                $candidates += @{ Payload = @{ name = $n }; Label = $n; Name = $n; Id = $null }
            }
            $seenNames[$n.ToLower()] = $true
        }
    }

    # Built-in SDP / SDP MSP status name fallbacks (ManageEngine default is "Onhold" without space)
    $fallbackNames = @()
    if (-not [string]::IsNullOrWhiteSpace($MEStatusOnHold)) { $fallbackNames += $MEStatusOnHold.Trim() }
    $fallbackNames += @("Onhold", "On-Hold", "On Hold", "Hold", "On-hold", "On hold")

    foreach ($fn in $fallbackNames) {
        $key = $fn.ToLower()
        if (-not $seenNames.ContainsKey($key)) {
            $seenNames[$key] = $true
            $candidates += @{ Payload = @{ name = $fn }; Label = $fn; Name = $fn; Id = $null }
        }
    }

    $lastErr = ""
    foreach ($cand in $candidates) {
        $payload = @{
            request = @{
                status                 = $cand.Payload
                status_change_comments = $Comment
            }
        }
        $resp = Invoke-MEApi -Method PUT -Endpoint "requests/$TicketId" -Payload $payload -TimeoutSec $TimeoutSec -SuppressErrorLog $true

        # If SDP rejected something other than the status field (e.g., status_change_comments), retry without comments
        if (-not $resp -and -not [string]::IsNullOrWhiteSpace($script:LastMEApiError)) {
            $lastErr = $script:LastMEApiError
            if ($script:LastMEApiError -notmatch '"field"\s*:\s*"status"') {
                $resp = Invoke-MEApi -Method PUT -Endpoint "requests/$TicketId" -Payload @{
                    request = @{ status = $cand.Payload }
                } -TimeoutSec $TimeoutSec -SuppressErrorLog $true
                if ($resp) {
                    Add-MENote -TicketId $TicketId -NoteText $Comment -MarkFirstResponse $false -TimeoutSec $TimeoutSec | Out-Null
                } else {
                    $lastErr = $script:LastMEApiError
                }
            }
        }

        if ($resp) {
            # Cache winning status so all subsequent tickets succeed on the first call
            $script:ResolvedMEOnHoldStatus = @{
                id      = $cand.Id
                name    = $cand.Name
                Payload = $cand.Payload
                Label   = $cand.Label
            }
            Write-Log "Ticket #$TicketId moved to '$($cand.Label)' (Comment: $Comment)"
            return $true
        }
    }

    # All candidates failed - log actionable error with available SDP statuses if accessible
    $availInfo = ""
    $allStatuses = @(Get-MERequestStatuses -TimeoutSec ([math]::Min($TimeoutSec, 15)) -TicketId $TicketId)
    if ($allStatuses.Count -gt 0) {
        $listStr = ($allStatuses | ForEach-Object { "$($_.name) (ID $($_.id))" }) -join ", "
        $availInfo = " | Available SDP statuses: $listStr"
    }
    Write-Log "Failed to move Ticket #$TicketId to On-Hold. Last SDP error: $lastErr$availInfo (Tip: set `$MEStatusOnHold or `$MEStatusOnHoldId in ResourceMonitorConfig.ps1.)" "ERROR"
    return $false
}

function Set-METicketPriority {
    param(
        [string]$TicketId,
        [string]$Priority,
        [string]$NewSubject,
        [int]$TimeoutSec = 30
    )
    $payload = @{
        request = @{
            priority = @{ name = $Priority }
            subject  = $NewSubject
        }
    }
    $resp = Invoke-MEApi -Method PUT -Endpoint "requests/$TicketId" -Payload $payload -TimeoutSec $TimeoutSec
    if ($resp) {
        Write-Log "Ticket #$TicketId escalated to priority '$Priority'"
        return $true
    }
    return $false
}

function Test-METicketResolvedOrClosed {
    param(
        [string]$TicketId,
        [int]$TimeoutSec = 15
    )
    if ([string]::IsNullOrWhiteSpace($TicketId)) { return $true }

    $existing = Invoke-MEApi -Method GET -Endpoint "requests/$TicketId" -TimeoutSec $TimeoutSec -SuppressErrorLog $true
    if ($existing -and $existing.request -and $existing.request.status -and $existing.request.status.name) {
        $st = $existing.request.status.name.Trim()
        if ($st -ieq $MEStatusClosed -or $st -ieq $MEStatusResolved -or $st -ieq "Cancelled" -or $st -ieq "Canceled") {
            return $true
        }
        return $false
    }

    # If SDP explicitly reports the ticket does not exist / was deleted, treat as closed
    if ($script:LastMEApiError -match '4000|4004|not found|deleted|invalid') {
        return $true
    }

    return $false
}

function Close-METicket {
    param(
        [string]$TicketId,
        [string]$ResolutionText,
        [int]$TimeoutSec = 30
    )

    # Check if ticket was already manually closed in SDP
    $existing = Invoke-MEApi -Method GET -Endpoint "requests/$TicketId" -TimeoutSec $TimeoutSec
    if ($existing -and $existing.request -and $existing.request.status) {
        if ($existing.request.status.name -eq $MEStatusClosed) {
            Write-Log "Ticket #$TicketId is already Closed in ManageEngine."
            return $true
        }
    }

    # Step 1a: Add resolution via dedicated SDP v3 resolutions endpoint
    Invoke-MEApi -Method POST -Endpoint "requests/$TicketId/resolutions" -Payload @{
        resolution = @{ content = $ResolutionText }
    } -TimeoutSec $TimeoutSec | Out-Null

    # Step 1b: Move to Resolved (with minimal fallback if extra keys are rejected)
    $resResp = Invoke-MEApi -Method PUT -Endpoint "requests/$TicketId" -Payload @{
        request = @{
            resolution             = @{ content = $ResolutionText }
            status                 = @{ name = $MEStatusResolved }
            status_change_comments = $ResolutionText
        }
    } -TimeoutSec $TimeoutSec
    if (-not $resResp) {
        $resResp = Invoke-MEApi -Method PUT -Endpoint "requests/$TicketId" -Payload @{
            request = @{ status = @{ name = $MEStatusResolved } }
        } -TimeoutSec $TimeoutSec
    }
    if (-not $resResp) {
        Write-Log "Failed to move Ticket #$TicketId to '$MEStatusResolved'" "ERROR"
        return $false
    }
    Write-Log "Ticket #$TicketId moved to '$MEStatusResolved'"

    Start-Sleep -Seconds 2

    # Step 2: Close via /close endpoint (preferred in SDP v3)
    $closureInfo = @{
        requester_ack_resolution = $true
        requester_ack_comments   = $ResolutionText
        closure_comments         = $ResolutionText
    }
    if (-not [string]::IsNullOrWhiteSpace($MEClosureCode)) {
        $closureInfo["closure_code"] = @{ name = $MEClosureCode }
    }

    $closeResp = Invoke-MEApi -Method PUT -Endpoint "requests/$TicketId/close" -Payload @{
        request = @{ closure_info = $closureInfo }
    } -TimeoutSec $TimeoutSec
    if ($closeResp) {
        Write-Log "Ticket #$TicketId moved to '$MEStatusClosed'"
        return $true
    }

    # Fallback: direct status PUT to Closed
    $fallbackResp = Invoke-MEApi -Method PUT -Endpoint "requests/$TicketId" -Payload @{
        request = @{ status = @{ name = $MEStatusClosed } }
    } -TimeoutSec $TimeoutSec
    if ($fallbackResp) {
        Write-Log "Ticket #$TicketId moved to '$MEStatusClosed' (fallback PUT)"
        return $true
    }

    Write-Log "Ticket #$TicketId resolved, but closing failed. Will retry next cycle." "WARN"
    return $false
}
