#Requires -Version 7.0
Set-StrictMode -Version Latest

function Test-SafeExcelPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$FilePath,

        [Parameter()]
        [string]$AllowedBaseDirectory = '',

        [Parameter()]
        [string[]]$AllowedBaseDirectories = @()
    )

    if ([string]::IsNullOrWhiteSpace($FilePath)) {
        return [pscustomobject]@{ IsValid = $false; ResolvedPath = ''; Reason = 'Excel file path is empty.' }
    }

    $bases = @()
    if (-not [string]::IsNullOrWhiteSpace($AllowedBaseDirectory)) { $bases += $AllowedBaseDirectory }
    if ($AllowedBaseDirectories.Count -gt 0) { $bases += $AllowedBaseDirectories }

    $sep = [System.IO.Path]::DirectorySeparatorChar
    $fullPath = [System.IO.Path]::GetFullPath($FilePath)

    $withinAllowed = $false
    foreach ($b in $bases) {
        if ([string]::IsNullOrWhiteSpace($b)) { continue }
        $fullBase = [System.IO.Path]::GetFullPath($b).TrimEnd($sep) + $sep
        if ($fullPath.StartsWith($fullBase, [System.StringComparison]::OrdinalIgnoreCase)) {
            $withinAllowed = $true
            break
        }
    }

    if ($bases.Count -gt 0 -and -not $withinAllowed) {
        return [pscustomobject]@{ IsValid = $false; ResolvedPath = ''; Reason = 'File path escapes the allowed input directories.' }
    }

    if ([System.IO.Path]::GetExtension($fullPath) -notin @('.xlsx', '.xlsm')) {
        return [pscustomobject]@{ IsValid = $false; ResolvedPath = ''; Reason = 'Only .xlsx and .xlsm Excel workbooks are permitted.' }
    }

    if (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) {
        return [pscustomobject]@{ IsValid = $false; ResolvedPath = ''; Reason = "Excel file does not exist: $fullPath" }
    }

    return [pscustomobject]@{ IsValid = $true; ResolvedPath = $fullPath; Reason = '' }
}

function Test-WorkbookHeaders {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string[]]$ActualHeaders,

        [Parameter(Mandatory)]
        [hashtable]$ColumnMap
    )

    $missing = @()
    if ($ActualHeaders -notcontains $ColumnMap.Operation) {
        $missing += $ColumnMap.Operation
    }

    return [pscustomobject]@{
        IsValid        = ($missing.Count -eq 0)
        MissingHeaders = $missing
    }
}

function ConvertTo-WorklogTimeSpent {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$DurationText
    )

    if ([string]::IsNullOrWhiteSpace($DurationText)) {
        return [pscustomobject]@{ IsValid = $true; Hours = 0; Minutes = 0; HasValue = $false; Error = '' }
    }

    $trimmed = $DurationText.Trim()
    $cleaned = [regex]::Replace($trimmed, '\s*(AM|PM)$', '', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)

    if ($cleaned -match '^(\d{1,3}):([0-5]\d)(?::([0-5]\d))?$') {
        $h = [int]$Matches[1]
        $m = [int]$Matches[2]
        $s = if ($Matches[3]) { [int]$Matches[3] } else { 0 }
        if ($s -ge 30) {
            $m++
            if ($m -ge 60) { $h++; $m -= 60 }
        }
        if ($h -eq 0 -and $m -eq 0) {
            return [pscustomobject]@{ IsValid = $false; Hours = 0; Minutes = 0; HasValue = $false; Error = 'Worklog_Time must be greater than 0.' }
        }
        return [pscustomobject]@{ IsValid = $true; Hours = $h; Minutes = $m; HasValue = $true; Error = '' }
    }

    if ($trimmed -match '^\d+$') {
        $totalMins = [int]$trimmed
        if ($totalMins -le 0) {
            return [pscustomobject]@{ IsValid = $false; Hours = 0; Minutes = 0; HasValue = $false; Error = 'Worklog_Time minutes must be > 0.' }
        }
        return [pscustomobject]@{
            IsValid  = $true
            Hours    = [int][math]::Floor($totalMins / 60)
            Minutes  = ($totalMins % 60)
            HasValue = $true
            Error    = ''
        }
    }

    if ($trimmed -match '^0?\.\d+$') {
        $totalMins = [int][math]::Round([double]$trimmed * 24.0 * 60.0)
        if ($totalMins -le 0) {
            return [pscustomobject]@{ IsValid = $false; Hours = 0; Minutes = 0; HasValue = $false; Error = 'Worklog_Time fraction must be > 0.' }
        }
        return [pscustomobject]@{
            IsValid  = $true
            Hours    = [int][math]::Floor($totalMins / 60)
            Minutes  = ($totalMins % 60)
            HasValue = $true
            Error    = ''
        }
    }

    return [pscustomobject]@{
        IsValid  = $false
        Hours    = 0
        Minutes  = 0
        HasValue = $false
        Error    = "Invalid Worklog_Time '$trimmed'. Use 'HH:mm', 'HH:mm:ss', or total minutes."
    }
}

function ConvertTo-SdpLocalDateTime {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$DateTimeText,

        [Parameter()]
        [AllowNull()]
        [Nullable[datetime]]$FallbackDate = $null
    )

    if ([string]::IsNullOrWhiteSpace($DateTimeText)) { return $null }

    $cleaned = ([regex]::Replace($DateTimeText.Trim(), '\s+', ' ')).Trim()

    # Handle mixed 24-hour clock + AM/PM typos (e.g. "06/12/2026 19:00 PM" or "06-12-2026 17:00:00 PM")
    $cleaned = [regex]::Replace(
        $cleaned,
        '(?i)\b(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)\b',
        {
            param($m)
            $hr = [int]$m.Groups[1].Value
            $secPart = if ($m.Groups[3].Success) { ':' + $m.Groups[3].Value } else { '' }
            if ($hr -ge 13 -or $hr -eq 0) {
                return "$($m.Groups[1].Value):$($m.Groups[2].Value)$secPart"
            }
            return "$($m.Groups[1].Value):$($m.Groups[2].Value)$secPart $($m.Groups[4].Value.ToUpperInvariant())"
        }
    )

    # Support time-only end value when a start date is already known (e.g. "06-12-2026 17:00:00 / 19:00:00")
    if ($null -ne $FallbackDate -and $cleaned -match '^\d{1,2}:\d{2}(?::\d{2})?(?:\s*(?:AM|PM))?$') {
        $cleaned = $FallbackDate.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture) + ' ' + $cleaned
    }

    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $styles = [System.Globalization.DateTimeStyles]::AllowWhiteSpaces
    $formats = @(
        # ISO formats
        'yyyy-MM-dd HH:mm:ss', 'yyyy-MM-dd HH:mm', 'yyyy-MM-dd H:mm:ss', 'yyyy-MM-dd H:mm',
        'yyyy-MM-ddTHH:mm:ss', 'yyyy-MM-ddTHH:mm',
        'yyyy-MM-dd hh:mm:ss tt', 'yyyy-MM-dd hh:mm tt', 'yyyy-MM-dd h:mm:ss tt', 'yyyy-MM-dd h:mm tt',
        'yyyy/MM/dd HH:mm:ss', 'yyyy/MM/dd HH:mm',
        # Named-month formats
        'dd-MMM-yyyy HH:mm:ss', 'dd-MMM-yyyy HH:mm', 'd-MMM-yyyy HH:mm:ss', 'd-MMM-yyyy HH:mm',
        'dd-MMM-yyyy hh:mm:ss tt', 'dd-MMM-yyyy hh:mm tt', 'd-MMM-yyyy h:mm:ss tt', 'd-MMM-yyyy h:mm tt',
        'dd/MMM/yyyy HH:mm:ss', 'dd/MMM/yyyy HH:mm', 'd/MMM/yyyy HH:mm:ss', 'd/MMM/yyyy HH:mm',
        'dd/MMM/yyyy hh:mm:ss tt', 'dd/MMM/yyyy hh:mm tt', 'd/MMM/yyyy h:mm:ss tt', 'd/MMM/yyyy h:mm tt',
        'dd MMM yyyy HH:mm:ss', 'dd MMM yyyy HH:mm', 'd MMM yyyy HH:mm:ss', 'd MMM yyyy HH:mm',
        'dd MMM yyyy hh:mm:ss tt', 'dd MMM yyyy hh:mm tt', 'd MMM yyyy h:mm:ss tt', 'd MMM yyyy h:mm tt',
        # DD-MM-YYYY and DD/MM/YYYY (preferred for India/IST sheets like 06-12-2026 = 06 Dec 2026)
        'dd-MM-yyyy HH:mm:ss', 'dd-MM-yyyy HH:mm', 'd-M-yyyy HH:mm:ss', 'd-M-yyyy HH:mm', 'd-M-yyyy H:mm:ss', 'd-M-yyyy H:mm',
        'dd-MM-yyyy hh:mm:ss tt', 'dd-MM-yyyy hh:mm tt', 'd-M-yyyy hh:mm:ss tt', 'd-M-yyyy hh:mm tt', 'd-M-yyyy h:mm:ss tt', 'd-M-yyyy h:mm tt',
        'dd/MM/yyyy HH:mm:ss', 'dd/MM/yyyy HH:mm', 'd/M/yyyy HH:mm:ss', 'd/M/yyyy HH:mm', 'd/M/yyyy H:mm:ss', 'd/M/yyyy H:mm',
        'dd/MM/yyyy hh:mm:ss tt', 'dd/MM/yyyy hh:mm tt', 'd/M/yyyy hh:mm:ss tt', 'd/M/yyyy hh:mm tt', 'd/M/yyyy h:mm:ss tt', 'd/M/yyyy h:mm tt',
        # Fallback MM/dd/yyyy and MM-dd-yyyy only when DD/MM fails (e.g. 12/25/2026)
        'MM/dd/yyyy HH:mm:ss', 'MM/dd/yyyy HH:mm', 'M/d/yyyy H:mm:ss', 'M/d/yyyy H:mm',
        'MM/dd/yyyy hh:mm:ss tt', 'MM/dd/yyyy hh:mm tt', 'M/d/yyyy h:mm:ss tt', 'M/d/yyyy h:mm tt',
        'MM-dd-yyyy HH:mm:ss', 'MM-dd-yyyy HH:mm', 'M-d-yyyy H:mm:ss', 'M-d-yyyy H:mm',
        'MM-dd-yyyy hh:mm:ss tt', 'MM-dd-yyyy hh:mm tt', 'M-d-yyyy h:mm:ss tt', 'M-d-yyyy h:mm tt'
    )

    $parsed = [datetime]::MinValue
    foreach ($fmt in $formats) {
        if ([datetime]::TryParseExact($cleaned, $fmt, $inv, $styles, [ref]$parsed)) {
            return [datetime]::SpecifyKind($parsed, [System.DateTimeKind]::Local)
        }
    }

    return $null
}

function ConvertTo-SdpWorklogTimeRange {
    [CmdletBinding()]
    param(
        [AllowNull()][AllowEmptyString()][string]$StartEndText = '',
        [AllowNull()][AllowEmptyString()][string]$StartText = '',
        [AllowNull()][AllowEmptyString()][string]$EndText = '',
        [Parameter()][int]$DurationHours = 0,
        [Parameter()][int]$DurationMinutes = 0
    )

    $rawStart = if ($null -ne $StartText) { $StartText.Trim() } else { '' }
    $rawEnd   = if ($null -ne $EndText) { $EndText.Trim() } else { '' }
    $rawRange = if ($null -ne $StartEndText) { $StartEndText.Trim() } else { '' }

    if ([string]::IsNullOrWhiteSpace($rawStart) -and [string]::IsNullOrWhiteSpace($rawEnd) -and [string]::IsNullOrWhiteSpace($rawRange)) {
        return [pscustomobject]@{
            IsValid         = $true
            HasRange        = $false
            StartLocal      = $null
            EndLocal        = $null
            StartEpochMs    = ''
            EndEpochMs      = ''
            DurationHours   = 0
            DurationMinutes = 0
            Error           = ''
        }
    }

    if ([string]::IsNullOrWhiteSpace($rawStart) -and [string]::IsNullOrWhiteSpace($rawEnd) -and -not [string]::IsNullOrWhiteSpace($rawRange)) {
        # Split on spaced separator or Excel newline (Alt+Enter) first so slashes inside dates (06/12/2026) are never broken
        $parts = @([regex]::Split($rawRange, '(?i)(?:\s+(?:/|\||to|-|–|—)\s+|\r?\n+)') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        if ($parts.Count -ne 2) {
            # Fallback for unspaced separator right after a time token (e.g. 17:00:00/06-12-2026 19:00:00)
            $parts = @([regex]::Split($rawRange, '(?i)(?<=(?:\d{2}:\d{2}(?::\d{2})?|(?:AM|PM)))\s*[/|\-–—]\s*') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        }
        if ($parts.Count -ne 2) {
            return [pscustomobject]@{
                IsValid = $false; HasRange = $false; StartLocal = $null; EndLocal = $null
                StartEpochMs = ''; EndEpochMs = ''; DurationHours = 0; DurationMinutes = 0
                Error = "Invalid Worklog_Start and End Time '$rawRange'. Use 'DD-MM-YYYY HH:mm:ss / DD-MM-YYYY HH:mm:ss'."
            }
        }
        $rawStart = $parts[0].Trim()
        $rawEnd   = $parts[1].Trim()
    }

    $startDt = if (-not [string]::IsNullOrWhiteSpace($rawStart)) { ConvertTo-SdpLocalDateTime -DateTimeText $rawStart } else { $null }
    if (-not [string]::IsNullOrWhiteSpace($rawStart) -and $null -eq $startDt) {
        return [pscustomobject]@{
            IsValid = $false; HasRange = $false; StartLocal = $null; EndLocal = $null
            StartEpochMs = ''; EndEpochMs = ''; DurationHours = 0; DurationMinutes = 0
            Error = "Could not parse Worklog Start Time '$rawStart'. Use 'DD-MM-YYYY HH:mm:ss' (e.g. 06-12-2026 17:00:00)."
        }
    }

    $endDt = if (-not [string]::IsNullOrWhiteSpace($rawEnd)) { ConvertTo-SdpLocalDateTime -DateTimeText $rawEnd -FallbackDate $startDt } else { $null }
    if (-not [string]::IsNullOrWhiteSpace($rawEnd) -and $null -eq $endDt) {
        return [pscustomobject]@{
            IsValid = $false; HasRange = $false; StartLocal = $null; EndLocal = $null
            StartEpochMs = ''; EndEpochMs = ''; DurationHours = 0; DurationMinutes = 0
            Error = "Could not parse Worklog End Time '$rawEnd'. Use 'DD-MM-YYYY HH:mm:ss' (e.g. 06-12-2026 19:00:00)."
        }
    }

    $durTotalMins = ($DurationHours * 60) + $DurationMinutes
    if ($null -ne $startDt -and $null -eq $endDt -and $durTotalMins -gt 0) {
        $endDt = $startDt.AddMinutes($durTotalMins)
    }
    elseif ($null -eq $startDt -and $null -ne $endDt -and $durTotalMins -gt 0) {
        $startDt = $endDt.AddMinutes(-$durTotalMins)
    }

    if ($null -eq $startDt -or $null -eq $endDt) {
        return [pscustomobject]@{
            IsValid = $false; HasRange = $false; StartLocal = $null; EndLocal = $null
            StartEpochMs = ''; EndEpochMs = ''; DurationHours = 0; DurationMinutes = 0
            Error = 'Both Worklog Start Time and End Time are required (or provide one together with Worklog_Time).'
        }
    }

    if ($endDt -le $startDt) {
        return [pscustomobject]@{
            IsValid = $false; HasRange = $false; StartLocal = $startDt; EndLocal = $endDt
            StartEpochMs = ''; EndEpochMs = ''; DurationHours = 0; DurationMinutes = 0
            Error = "Worklog End Time ($($endDt.ToString('yyyy-MM-dd HH:mm:ss'))) must be later than Start Time ($($startDt.ToString('yyyy-MM-dd HH:mm:ss')))."
        }
    }

    $totalMins = [int][math]::Round(($endDt - $startDt).TotalMinutes)
    if ($totalMins -le 0) { $totalMins = 1 }

    $startMs = [DateTimeOffset]::new($startDt).ToUnixTimeMilliseconds()
    $endMs   = [DateTimeOffset]::new($endDt).ToUnixTimeMilliseconds()

    return [pscustomobject]@{
        IsValid         = $true
        HasRange        = $true
        StartLocal      = $startDt
        EndLocal        = $endDt
        StartEpochMs    = [string]$startMs
        EndEpochMs      = [string]$endMs
        DurationHours   = [int][math]::Floor($totalMins / 60)
        DurationMinutes = ($totalMins % 60)
        Error           = ''
    }
}

function Test-TicketOperationRow {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [pscustomobject]$Record,

        [Parameter(Mandatory)]
        [hashtable]$Settings,

        [Parameter()]
        [switch]$ApproveDestructive
    )

    $errors = @()
    $op = ([string]$Record.Operation).Trim().ToUpperInvariant()
    $allowedOps = @($Settings.Operations.AllowedOperations)

    if ([string]::IsNullOrWhiteSpace($op)) {
        $errors += 'Operation is mandatory.'
    }
    elseif ($allowedOps -notcontains $op) {
        $errors += "Unsupported Operation '$op'. Allowed: $($allowedOps -join ', ')."
    }

    $ticketId = ([string]$Record.TicketId).Trim()
    $requiresTicketId = $op -in @('UPDATE_DESCRIPTION', 'ADD_WORKLOG', 'ON_HOLD', 'UPDATE_RESOLUTION', 'RESOLVE', 'CLOSE')
    if ($requiresTicketId) {
        if ([string]::IsNullOrWhiteSpace($ticketId)) {
            $errors += "Ticket_ID is mandatory for operation '$op'."
        }
        elseif ($ticketId -notmatch '^\d+$') {
            $errors += "Ticket_ID '$ticketId' must be numeric."
        }
    }

    switch ($op) {
        'CREATE' {
            if (-not [string]::IsNullOrWhiteSpace($ticketId)) {
                $errors += 'Ticket_ID must be blank for CREATE.'
            }
            if ([string]::IsNullOrWhiteSpace([string]$Record.Subject)) {
                $errors += 'Subject is mandatory for CREATE.'
            }
            if ([string]::IsNullOrWhiteSpace([string]$Record.Requester) -and [string]::IsNullOrWhiteSpace([string]$Record.RequesterEmail)) {
                $errors += 'Either Requester or Requester_Email is mandatory for CREATE.'
            }
            if ($Settings.Operations.ContainsKey('RequireAccountForCreate') -and $Settings.Operations.RequireAccountForCreate) {
                $acctVal = if ($Record.PSObject.Properties['Account']) { [string]$Record.Account } else { '' }
                if ([string]::IsNullOrWhiteSpace($acctVal)) {
                    $errors += 'Account is mandatory for CREATE.'
                }
            }
        }
        'UPDATE_DESCRIPTION' {
            if ([string]::IsNullOrWhiteSpace([string]$Record.Description)) {
                $errors += 'Description is mandatory for UPDATE_DESCRIPTION.'
            }
        }
        'ADD_WORKLOG' {
            if ([string]::IsNullOrWhiteSpace([string]$Record.WorklogDescription)) {
                $errors += 'Worklog_Description is mandatory for ADD_WORKLOG.'
            }
            $wlStartEnd = if ($Record.PSObject.Properties['WorklogStartEndTime']) { [string]$Record.WorklogStartEndTime } else { '' }
            $wlStart    = if ($Record.PSObject.Properties['WorklogStartTime'])    { [string]$Record.WorklogStartTime }    else { '' }
            $wlEnd      = if ($Record.PSObject.Properties['WorklogEndTime'])      { [string]$Record.WorklogEndTime }      else { '' }

            $parsedDur = ConvertTo-WorklogTimeSpent -DurationText ([string]$Record.WorklogTime)
            if (-not [string]::IsNullOrWhiteSpace([string]$Record.WorklogTime) -and -not $parsedDur.IsValid) {
                $errors += $parsedDur.Error
            }

            $parsedRange = ConvertTo-SdpWorklogTimeRange -StartEndText $wlStartEnd -StartText $wlStart -EndText $wlEnd -DurationHours $parsedDur.Hours -DurationMinutes $parsedDur.Minutes
            if (-not $parsedRange.IsValid) {
                $errors += $parsedRange.Error
            }

            if (-not $parsedDur.HasValue -and -not $parsedRange.HasRange) {
                $errors += 'Worklog_Time or Worklog_Start and End Time is mandatory for ADD_WORKLOG.'
            }
        }
        'ON_HOLD' {
            if ([string]::IsNullOrWhiteSpace([string]$Record.OnHoldReason)) {
                $errors += 'OnHold_Reason is mandatory for ON_HOLD.'
            }
        }
        'UPDATE_RESOLUTION' {
            if ([string]::IsNullOrWhiteSpace([string]$Record.Resolution)) {
                $errors += 'Resolution is mandatory for UPDATE_RESOLUTION.'
            }
        }
        'RESOLVE' {
            $rowApproved = ([string]$Record.ApprovalFlag).Trim().ToUpperInvariant() -in @('YES', 'TRUE', 'APPROVED', '1')
            if ($Settings.Operations.RequireApprovalForResolve -and (-not $ApproveDestructive.IsPresent -or -not $rowApproved)) {
                return [pscustomobject]@{
                    IsValid         = $false
                    PendingApproval = $true
                    Errors          = @('RESOLVE requires both -ApproveDestructive flag and row Approved=YES.')
                }
            }
        }
        'CLOSE' {
            $rowApproved = ([string]$Record.ApprovalFlag).Trim().ToUpperInvariant() -in @('YES', 'TRUE', 'APPROVED', '1')
            if ($Settings.Operations.RequireApprovalForClose -and (-not $ApproveDestructive.IsPresent -or -not $rowApproved)) {
                return [pscustomobject]@{
                    IsValid         = $false
                    PendingApproval = $true
                    Errors          = @('CLOSE requires both -ApproveDestructive flag and row Approved=YES.')
                }
            }
        }
    }

    return [pscustomobject]@{
        IsValid         = ($errors.Count -eq 0)
        PendingApproval = $false
        Errors          = $errors
    }
}

Export-ModuleMember -Function @(
    'Test-SafeExcelPath',
    'Test-WorkbookHeaders',
    'Test-TicketOperationRow',
    'ConvertTo-WorklogTimeSpent',
    'ConvertTo-SdpWorklogTimeRange'
)

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAjLLEA3W023B9I
# 7L1nB/fqmP65qXdth397BqDeR7J91aCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
# sEYOoLNSKM8TMA0GCSqGSIb3DQEBCwUAMDcxNTAzBgNVBAMMLE1hbmFnZUVuZ2lu
# ZS1UaWNrZXQtQXV0b21hdGlvbiBMb2NhbCBTaWduaW5nMB4XDTI2MTIwNTE0NTYy
# NVoXDTI5MTIwNTE1MDYyNVowNzE1MDMGA1UEAwwsTWFuYWdlRW5naW5lLVRpY2tl
# dC1BdXRvbWF0aW9uIExvY2FsIFNpZ25pbmcwggEiMA0GCSqGSIb3DQEBAQUAA4IB
# DwAwggEKAoIBAQCm1/zGhGYKZaGCtMNse5wQgO/yGsLwKKC1+LpUj0atuNhzcfll
# kwlzvBjoiJwLuW0qjDeQg8JU8qt4/jjFDnJc+8wk78DZlAeMWRFe0cipSP/Bx7dh
# HXWe2/pHq1s5/06fezczmyZiyJpFZjE7oaohE4L0SIwOP9u5pXI8uoIy/rJBxdQg
# 355JJGO7Rm81972tfQY8YLEa16zOfuAXtqdEzsYd5K6jKQVY/HI9n1/BI7Z5h5O8
# d0M5MhaUHA8eyfk5uMZe39jbO4Uf7cIfzYU9xZuqdZp98Wty4kVY02wzeEDXVq2q
# oD+8oGO7+IMovFI+c4nzcQSe1Hinr1jHOSSFAgMBAAGjRjBEMA4GA1UdDwEB/wQE
# AwIHgDATBgNVHSUEDDAKBggrBgEFBQcDAzAdBgNVHQ4EFgQUnxqvPzzn8Q4/B1N0
# 4JyhdpwaEQowDQYJKoZIhvcNAQELBQADggEBABLf94lU0GrwxWiMqf+Zwq3qyyUR
# qewcZQt8iUyFNv17MEhlJ5AU0jj9jVgLb5h0qnXZJS7EqjZuYnU5Ns1zWlfRb6LB
# 672jpY/aaBgceet6yYYmokAVd39j/SzIR1zP1cN1rvSYQDiRKylCaGG+BgV7B6yy
# TvemaTDD4Jotsjbjgr+VgCDRA2N6ghJYtlXYtpp6YdX2sUFg5AwXvXdIFh+CZdre
# tsyYqBsjSzkt2ftHNqHrCM4MkLlpoLAb6YLe64o8+FlZHgf561w6nuKmxWEerYso
# imijkaYsHLLJ9g5Q0m/c1iocIZJysC+ehPpgkom1jbwLP7Wy6MYuW3LDgGExggH9
# MIIB+QIBATBLMDcxNTAzBgNVBAMMLE1hbmFnZUVuZ2luZS1UaWNrZXQtQXV0b21h
# dGlvbiBMb2NhbCBTaWduaW5nAhBlaJYan8UYsEYOoLNSKM8TMA0GCWCGSAFlAwQC
# AQUAoIGEMBgGCisGAQQBgjcCAQwxCjAIoAKAAKECgAAwGQYJKoZIhvcNAQkDMQwG
# CisGAQQBgjcCAQQwHAYKKwYBBAGCNwIBCzEOMAwGCisGAQQBgjcCARUwLwYJKoZI
# hvcNAQkEMSIEIGG4cWpdRvMeRLOJMYpkEVwnuOPko1eLLPsiGRYn9KYGMA0GCSqG
# SIb3DQEBAQUABIIBAEquN8FUxvf2kDFe7F7wiLuinyyfizaF+XR8toELXWhZTLxo
# RoJkFpe/ZDYSUMZviGMBjPkjfeVrZAUc7mxisir2mel1a7szKjeXpVcuLAXpmR7I
# BChIBPMDN7DsqXhOZ1tGIY5Wm0p91pzgbagYns8PKaAWyyCu7xbFtwUYeQdCOZQ5
# m3yZvmYVkB7uPrZMvSGmcwtt25+yiAhARYq6ZbPIcdFIJDoPfQWKpZKwPDDPMHI1
# 5Ur2/n2rhb2W+CHaypAiZwEWvJohrGQeqFswZMsvLXc2NxGSxDyPDqWBHekCE1HZ
# FAM+EG2MBRrM3S82cjoqjAZftipSNFGFTO1Yib8=
# SIG # End signature block
