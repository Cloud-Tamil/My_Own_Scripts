#Requires -Version 7.0
Set-StrictMode -Version Latest

function Get-RequestStatusName {
    param([AllowNull()][object]$Response)
    if ($null -eq $Response -or -not $Response.Success -or $null -eq $Response.Body) { return '' }
    $reqProp    = $Response.Body.PSObject.Properties['request']
    $reqObj     = if ($null -ne $reqProp) { $reqProp.Value } else { $null }
    $statusProp = if ($null -ne $reqObj) { $reqObj.PSObject.Properties['status'] } else { $null }
    $statusObj  = if ($null -ne $statusProp) { $statusProp.Value } else { $null }
    $nameProp   = if ($null -ne $statusObj) { $statusObj.PSObject.Properties['name'] } else { $null }
    if ($null -ne $nameProp -and $null -ne $nameProp.Value) { return ([string]$nameProp.Value).Trim() }
    return ''
}

function Set-SdpTicketOnHold {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][pscustomobject]$Record,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null
    )

    $ticketId     = ([string]$Record.TicketId).Trim()
    $onHoldStatus = if ($Settings.Operations.ContainsKey('OnHoldStatusName') -and -not [string]::IsNullOrWhiteSpace($Settings.Operations.OnHoldStatusName)) {
        ([string]$Settings.Operations.OnHoldStatusName).Trim()
    } else {
        'On Hold'
    }

    $existing = Get-SdpTicket -TicketId $ticketId -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
    if (-not $existing.Success) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $existing.HttpStatusCode
            ResultMessage = "Ticket $ticketId could not be retrieved before moving to On Hold."; ErrorDetails = $existing.Message
        }
    }

    $currentStatus = Get-RequestStatusName -Response $existing
    if ($currentStatus -ieq $onHoldStatus -or ($currentStatus -replace '[\s\-]+', '').ToLowerInvariant() -eq 'onhold') {
        return [pscustomobject]@{
            ExecutionStatus = 'SKIPPED'; TicketId = $ticketId; ApiStatusCode = 200
            ResultMessage = "Ticket $ticketId is already in '$currentStatus' status."; ErrorDetails = ''
        }
    }

    $onHoldComment = if (-not [string]::IsNullOrWhiteSpace([string]$Record.OnHoldReason)) {
        ([string]$Record.OnHoldReason).Trim()
    } else {
        'Moved to On Hold via automation workflow.'
    }

    $endpoint = $Settings.Endpoints.RequestById -f $ticketId
    $statusNamesToTry = [System.Collections.Generic.List[string]]::new()
    foreach ($candidate in @($onHoldStatus, 'Onhold', 'On Hold', 'On-Hold', 'Pending')) {
        if (-not [string]::IsNullOrWhiteSpace($candidate) -and -not $statusNamesToTry.Contains($candidate)) {
            $statusNamesToTry.Add($candidate)
        }
    }

    $resp = $null
    $usedStatus = $onHoldStatus
    $commentsRejected = $false

    foreach ($statusCandidate in $statusNamesToTry) {
        $usedStatus = $statusCandidate
        $reqBody = @{ status = @{ name = $statusCandidate } }
        if (-not $commentsRejected) {
            $reqBody.status_change_comments = $onHoldComment
        }

        $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $endpoint `
            -InputData @{ request = $reqBody } -SecureToken $SecureToken -Idempotent -RowNumber $Record.RowNumber `
            -Operation 'ON_HOLD' -TicketId $ticketId

        # If SDP rejects status_change_comments as an invalid field, retry status change alone and add reason as a note
        if (-not $resp.Success -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'status_change_comments')) {
            $commentsRejected = $true
            $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $endpoint `
                -InputData @{ request = @{ status = @{ name = $statusCandidate } } } -SecureToken $SecureToken -Idempotent -RowNumber $Record.RowNumber `
                -Operation 'ON_HOLD' -TicketId $ticketId
        }

        if ($resp.Success) { break }
        if ($resp.HttpStatusCode -ne 400 -or ($resp.Message -notmatch 'field:\s*status')) { break }
    }

    if (-not $resp.Success) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $resp.HttpStatusCode
            ResultMessage = "Failed to move ticket $ticketId to '$onHoldStatus'."; ErrorDetails = $resp.Message
        }
    }

    # If status_change_comments was not accepted on PUT, record the OnHold reason as a ticket note (best effort)
    if ($commentsRejected -and $onHoldComment) {
        $notesEndpoint = if ($Settings.Endpoints.ContainsKey('RequestNotes') -and $Settings.Endpoints.RequestNotes) {
            $Settings.Endpoints.RequestNotes -f $ticketId
        } else { "/api/v3/requests/$ticketId/notes" }
        [void](Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $notesEndpoint `
            -InputData @{ note = @{ description = "On Hold Reason: $onHoldComment"; show_to_requester = $false } } `
            -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'ON_HOLD_NOTE' -TicketId $ticketId)
    }

    $verify       = Get-SdpTicket -TicketId $ticketId -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
    $actualStatus = Get-RequestStatusName -Response $verify

    if ($actualStatus -ine $usedStatus -and ($actualStatus -replace '[\s\-]+', '').ToLowerInvariant() -notin @('onhold', 'pending')) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $verify.HttpStatusCode
            ResultMessage = "On Hold verification failed. Expected '$usedStatus', got '$actualStatus'."
            ErrorDetails  = 'Post-update status mismatch.'
        }
    }

    return [pscustomobject]@{
        ExecutionStatus = 'SUCCESS'; TicketId = $ticketId; ApiStatusCode = $resp.HttpStatusCode
        ResultMessage = "Ticket moved to '$actualStatus' and verified."; ErrorDetails = ''
    }
}

Export-ModuleMember -Function @('Set-SdpTicketOnHold')

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDsO1zK41j3ciqF
# 1yNNHkLTqWv9IGSftcQoiCGVEUo+EaCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEII5MixJ55wtdw+sVJWK96wMzE4Bsbq3fCl2cb2nNYCpIMA0GCSqG
# SIb3DQEBAQUABIIBAB2NpibQj7y7P36CdLZgHofc/m+kulyp6Cgh0Uc2u1Yx7Z81
# uGbX8PnFldxmf5HOmyNoS7jl0mN6I1YiNrVQn3cqqP1mT3Lji8c/UP0NEk5j7pwm
# 0FSxdBIcLRsRMLuUNnG9sqa39FjzueGxAm22FOwp8bi0vpzrjxDixFpn0D70EG1N
# 5Pk1B7SORndfq4d09uoyS6cazwQMDHa5TEkjyUy1vSWYsvHM8oGN+arCJJsm1TXS
# r9zVrCm2bcvXNPXzTfP89dJu17hUGfFhe3RDLzVk9nIBrR3IGIZkSDyw9c4vZ0EJ
# GZFSspKF9+Zg/hZCoGYHXCjyk9BxGMThQ8maISo=
# SIG # End signature block
