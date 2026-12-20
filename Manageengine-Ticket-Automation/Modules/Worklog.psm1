#Requires -Version 7.0
Set-StrictMode -Version Latest

function Add-SdpTicketWorklog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][pscustomobject]$Record,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null
    )

    $ticketId = ([string]$Record.TicketId).Trim()
    $existing = Get-SdpTicket -TicketId $ticketId -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
    if (-not $existing.Success) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $existing.HttpStatusCode
            ResultMessage = "Ticket $ticketId not found for worklog addition."; ErrorDetails = $existing.Message
        }
    }

    $worklogObj = @{ description = ([string]$Record.WorklogDescription).Trim() }
    $duration   = ConvertTo-WorklogTimeSpent -DurationText ([string]$Record.WorklogTime)

    $wlStartEnd = if ($Record.PSObject.Properties['WorklogStartEndTime']) { [string]$Record.WorklogStartEndTime } else { '' }
    $wlStart    = if ($Record.PSObject.Properties['WorklogStartTime'])    { [string]$Record.WorklogStartTime }    else { '' }
    $wlEnd      = if ($Record.PSObject.Properties['WorklogEndTime'])      { [string]$Record.WorklogEndTime }      else { '' }

    $timeRange = ConvertTo-SdpWorklogTimeRange `
        -StartEndText $wlStartEnd `
        -StartText $wlStart `
        -EndText $wlEnd `
        -DurationHours $duration.Hours `
        -DurationMinutes $duration.Minutes

    if (-not $timeRange.IsValid) {
        return [pscustomobject]@{
            ExecutionStatus = 'VALIDATION_FAILED'; TicketId = $ticketId; ApiStatusCode = 0
            ResultMessage = 'Invalid worklog Start/End time in Excel.'; ErrorDetails = $timeRange.Error
        }
    }

    $effectiveHours   = $duration.Hours
    $effectiveMinutes = $duration.Minutes
    $hasEffectiveDur  = $duration.HasValue

    if ($timeRange.HasRange) {
        $worklogObj.start_time = @{ value = $timeRange.StartEpochMs }
        $worklogObj.end_time   = @{ value = $timeRange.EndEpochMs }
        $worklogObj.include_nonoperational_hours = $true

        # Keep time_spent consistent with End - Start so SDP preserves the exact Start & End timestamps
        if ($duration.HasValue -and (($duration.Hours * 60 + $duration.Minutes) -ne ($timeRange.DurationHours * 60 + $timeRange.DurationMinutes))) {
            Write-AutomationLog -Level 'WARN' -Message (
                "Worklog_Time ($($duration.Hours):$($duration.Minutes.ToString('00'))) differs from Worklog_Start/End range ($($timeRange.DurationHours):$($timeRange.DurationMinutes.ToString('00'))). Using Start/End duration so SDP preserves your exact Start & End timestamps."
            ) -RowNumber $Record.RowNumber -Operation 'ADD_WORKLOG' -TicketId $ticketId
        }

        $effectiveHours   = $timeRange.DurationHours
        $effectiveMinutes = $timeRange.DurationMinutes
        $hasEffectiveDur  = $true

        Write-AutomationLog -Level 'INFO' -Message (
            "Worklog range parsed: Start=$($timeRange.StartLocal.ToString('dd-MM-yyyy HH:mm:ss')) (ms=$($timeRange.StartEpochMs)), End=$($timeRange.EndLocal.ToString('dd-MM-yyyy HH:mm:ss')) (ms=$($timeRange.EndEpochMs))."
        ) -RowNumber $Record.RowNumber -Operation 'ADD_WORKLOG' -TicketId $ticketId
    }

    if ($hasEffectiveDur) {
        $worklogObj.time_spent = @{ hours = [string]$effectiveHours; minutes = [string]$effectiveMinutes }
    }

    $ownerInput = ([string]$Record.Technician).Trim()
    if ([string]::IsNullOrWhiteSpace($ownerInput) -and $Record.PSObject.Properties['WorklogAddedBy']) {
        $ownerInput = ([string]$Record.WorklogAddedBy).Trim()
    }

    $ownerCandidates = @()
    if ($Settings.Operations.IncludeWorklogTechnician -and -not [string]::IsNullOrWhiteSpace($ownerInput)) {
        $resolvedTech = Resolve-SdpTechnician `
            -TechnicianValue $ownerInput `
            -Settings $Settings `
            -SecureToken $SecureToken `
            -RequesterValue ([string]$Record.Requester) `
            -RequesterEmail ([string]$Record.RequesterEmail) `
            -RowNumber $Record.RowNumber
        if ($null -ne $resolvedTech -and $resolvedTech.Candidates.Count -gt 0) {
            $ownerCandidates = @($resolvedTech.Candidates)
            $worklogObj.owner = $ownerCandidates[0]
        }
        else {
            $worklogObj.owner = @{ name = $ownerInput }
        }
    }

    $endpoint = $Settings.Endpoints.Worklogs -f $ticketId
    $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $endpoint `
        -InputData @{ worklog = $worklogObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber `
        -Operation 'ADD_WORKLOG' -TicketId $ticketId

    # Retry without include_nonoperational_hours if SDP build rejects that flag
    if (-not $resp.Success -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'include_nonoperational_hours') -and $worklogObj.ContainsKey('include_nonoperational_hours')) {
        $worklogObj.Remove('include_nonoperational_hours')
        $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $endpoint `
            -InputData @{ worklog = $worklogObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber `
            -Operation 'ADD_WORKLOG' -TicketId $ticketId
    }

    # Retry alternate time_spent format (milliseconds value, then omitted when start_time/end_time are set) if SDP rejects {hours, minutes}
    if (-not $resp.Success -and $hasEffectiveDur -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'field:\s*time_spent')) {
        $totalMs = ([long]$effectiveHours * 60L + [long]$effectiveMinutes) * 60000L
        $worklogObj.time_spent = @{ value = [string]$totalMs }
        $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $endpoint `
            -InputData @{ worklog = $worklogObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber `
            -Operation 'ADD_WORKLOG' -TicketId $ticketId

        if (-not $resp.Success -and $timeRange.HasRange -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'field:\s*time_spent') -and $worklogObj.ContainsKey('time_spent')) {
            $worklogObj.Remove('time_spent')
            $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $endpoint `
                -InputData @{ worklog = $worklogObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber `
                -Operation 'ADD_WORKLOG' -TicketId $ticketId
        }
    }

    # Retry without owner if SDP rejects owner field (defaults to authenticated API technician)
    if (-not $resp.Success -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'field:\s*owner')) {
        for ($idx = 1; $idx -lt $ownerCandidates.Count; $idx++) {
            $worklogObj.owner = $ownerCandidates[$idx]
            $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $endpoint `
                -InputData @{ worklog = $worklogObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber `
                -Operation 'ADD_WORKLOG' -TicketId $ticketId
            if ($resp.Success -or ($resp.Message -notmatch 'field:\s*owner')) { break }
        }
        if (-not $resp.Success -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'field:\s*owner') -and $worklogObj.ContainsKey('owner')) {
            Write-AutomationLog -Level 'WARN' -Message "Worklog owner rejected by SDP for ticket $ticketId. Retrying with authenticated user." -RowNumber $Record.RowNumber -Operation 'ADD_WORKLOG' -TicketId $ticketId
            $worklogObj.Remove('owner')
            $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $endpoint `
                -InputData @{ worklog = $worklogObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber `
                -Operation 'ADD_WORKLOG' -TicketId $ticketId
        }
    }

    if (-not $resp.Success) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $resp.HttpStatusCode
            ResultMessage = 'Worklog addition failed.'; ErrorDetails = $resp.Message
        }
    }

    $wlProp    = if ($null -ne $resp.Body) { $resp.Body.PSObject.Properties['worklog'] } else { $null }
    $wlObj     = if ($null -ne $wlProp) { $wlProp.Value } else { $null }
    $idProp    = if ($null -ne $wlObj) { $wlObj.PSObject.Properties['id'] } else { $null }
    $worklogId = if ($null -ne $idProp -and $null -ne $idProp.Value) { [string]$idProp.Value } else { '' }

    $startDisp = ''
    $endDisp   = ''
    if ($null -ne $wlObj) {
        $stProp = $wlObj.PSObject.Properties['start_time']
        if ($null -ne $stProp -and $null -ne $stProp.Value -and $stProp.Value.PSObject.Properties['display_value']) {
            $startDisp = [string]$stProp.Value.display_value
        }
        $etProp = $wlObj.PSObject.Properties['end_time']
        if ($null -ne $etProp -and $null -ne $etProp.Value -and $etProp.Value.PSObject.Properties['display_value']) {
            $endDisp = [string]$etProp.Value.display_value
        }
    }

    $rangeSummary = if ($startDisp -and $endDisp) { " | Start: $startDisp | End: $endDisp" } else { '' }
    $msg = if ($worklogId) { "Worklog added and verified (Worklog ID: $worklogId$rangeSummary)." } else { "Worklog added (HTTP 2xx / SDP 2000$rangeSummary)." }
    return [pscustomobject]@{
        ExecutionStatus = 'SUCCESS'; TicketId = $ticketId; ApiStatusCode = $resp.HttpStatusCode
        ResultMessage = $msg; ErrorDetails = ''
    }
}

Export-ModuleMember -Function @('Add-SdpTicketWorklog')

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCApZcyfsTvoa/6H
# eixycz61cwoerj2CurF7FWHAYIZ4GqCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIKpdM8KpXDdLCk4y/8cUmaysc/qJ/8uO3jVdHDWCxz+OMA0GCSqG
# SIb3DQEBAQUABIIBAKK0hhEIKravlCz8I71befK9Z2S4FAwIk7ds+m4sTBAGlOIZ
# AZk8v7N26rUHPoxiBrCXiGAzhVTda1mFdplOAbyTSL+YPhA547o/uhn60nIC4JiX
# 4X1/HecPR7AHxabbiG8smE9gPzJSiCV7zXRpAZUxPdjcHJFJ5mxOqh2sgqMMzJ7F
# JDg3DTJZrsxh3zKX3GQEZ81FxNrDp33xAWsYHM5NARSSn8CdeifSx1im/a2I7x/Q
# LADrTYmWI9AKcuVBgyaxTiOvyMW0a4UKLMMvfuv5Npdgzf4mtEAzKzuQeWAFTLT0
# mXIZ6+FhBIWf2aydv8QwvcvpDgrnOLPO4e+XUsg=
# SIG # End signature block
