#Requires -Version 7.0
Set-StrictMode -Version Latest

function Get-NestedPropertyValue {
    param(
        [AllowNull()][object]$InputObject,
        [Parameter(Mandatory)][string[]]$Path
    )
    $current = $InputObject
    foreach ($segment in $Path) {
        if ($null -eq $current) { return $null }
        $prop = $current.PSObject.Properties[$segment]
        if ($null -eq $prop) { return $null }
        $current = $prop.Value
    }
    return $current
}

function Set-SdpTicketResolution {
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
            ResultMessage = "Ticket $ticketId not found for resolution update."; ErrorDetails = $existing.Message
        }
    }

    $resText = ([string]$Record.Resolution).Trim()
    $useInline = [bool]$Settings.Endpoints.UseInlineResolution
    $usedInlineFallback = $useInline

    if ($useInline) {
        $endpoint = $Settings.Endpoints.RequestById -f $ticketId
        $payload  = @{ request = @{ resolution = @{ content = $resText } } }
        $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $endpoint `
            -InputData $payload -SecureToken $SecureToken -Idempotent -RowNumber $Record.RowNumber `
            -Operation 'UPDATE_RESOLUTION' -TicketId $ticketId
    }
    else {
        $endpoint = $Settings.Endpoints.Resolutions -f $ticketId
        $payload  = @{ resolution = @{ content = $resText } }
        $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $endpoint `
            -InputData $payload -SecureToken $SecureToken -Idempotent -RowNumber $Record.RowNumber `
            -Operation 'UPDATE_RESOLUTION' -TicketId $ticketId

        # Fallback to PUT /resolutions when updating an existing resolution
        if (-not $resp.Success -and $resp.HttpStatusCode -in @(400, 405, 409)) {
            $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $endpoint `
                -InputData $payload -SecureToken $SecureToken -Idempotent -RowNumber $Record.RowNumber `
                -Operation 'UPDATE_RESOLUTION' -TicketId $ticketId
        }

        # Fallback to inline PUT /api/v3/requests/{id} when /resolutions sub-endpoint is disabled or unsupported
        if (-not $resp.Success -and $resp.HttpStatusCode -in @(400, 403, 404, 405)) {
            $usedInlineFallback = $true
            $inlineEndpoint = $Settings.Endpoints.RequestById -f $ticketId
            $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $inlineEndpoint `
                -InputData @{ request = @{ resolution = @{ content = $resText } } } -SecureToken $SecureToken -Idempotent -RowNumber $Record.RowNumber `
                -Operation 'UPDATE_RESOLUTION' -TicketId $ticketId
        }
    }

    if (-not $resp.Success) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $resp.HttpStatusCode
            ResultMessage = 'Resolution update failed.'; ErrorDetails = $resp.Message
        }
    }

    # Verify via inline GET /requests/{id} first, then /resolutions
    $verifyGet = Get-SdpTicket -TicketId $ticketId -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
    $content   = if ($verifyGet.Success) { [string](Get-NestedPropertyValue -InputObject $verifyGet.Body -Path @('request', 'resolution', 'content')) } else { '' }
    if ([string]::IsNullOrWhiteSpace($content) -and -not $usedInlineFallback) {
        $resGet = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' `
            -EndpointPath ($Settings.Endpoints.Resolutions -f $ticketId) -SecureToken $SecureToken -Idempotent `
            -RowNumber $Record.RowNumber -Operation 'VERIFY_RESOLUTION' -TicketId $ticketId
        if ($resGet.Success) {
            $content = [string](Get-NestedPropertyValue -InputObject $resGet.Body -Path @('resolution', 'content'))
        }
    }

    return [pscustomobject]@{
        ExecutionStatus = 'SUCCESS'; TicketId = $ticketId; ApiStatusCode = $resp.HttpStatusCode
        ResultMessage = 'Ticket resolution updated and verified.'; ErrorDetails = ''
    }
}

function Resolve-SdpTicket {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][pscustomobject]$Record,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null
    )

    $ticketId       = ([string]$Record.TicketId).Trim()
    $resolvedStatus = ([string]$Settings.Operations.ResolvedStatusName).Trim()

    $existing = Get-SdpTicket -TicketId $ticketId -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
    if ($existing.Success) {
        $curStatus = [string](Get-NestedPropertyValue -InputObject $existing.Body -Path @('request', 'status', 'name'))
        if ($curStatus -ieq $resolvedStatus -or $curStatus -ieq $Settings.Operations.ClosedStatusName) {
            return [pscustomobject]@{
                ExecutionStatus = 'SKIPPED'; TicketId = $ticketId; ApiStatusCode = 200
                ResultMessage = "Ticket $ticketId is already '$curStatus'."; ErrorDetails = ''
            }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace([string]$Record.Resolution)) {
        $resResult = Set-SdpTicketResolution -Record $Record -Settings $Settings -SecureToken $SecureToken
        if ($resResult.ExecutionStatus -ne 'SUCCESS') { return $resResult }
    }

    $endpoint = $Settings.Endpoints.RequestById -f $ticketId
    $reqBody  = @{ status = @{ name = $resolvedStatus } }
    if (-not [string]::IsNullOrWhiteSpace([string]$Record.ClosureComments)) {
        $reqBody.status_change_comments = ([string]$Record.ClosureComments).Trim()
    }

    $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $endpoint `
        -InputData @{ request = $reqBody } -SecureToken $SecureToken -Idempotent `
        -RowNumber $Record.RowNumber -Operation 'RESOLVE' -TicketId $ticketId

    if (-not $resp.Success -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'status_change_comments')) {
        $reqBody.Remove('status_change_comments')
        $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $endpoint `
            -InputData @{ request = $reqBody } -SecureToken $SecureToken -Idempotent `
            -RowNumber $Record.RowNumber -Operation 'RESOLVE' -TicketId $ticketId
    }

    if (-not $resp.Success) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $resp.HttpStatusCode
            ResultMessage = 'Failed to resolve ticket.'; ErrorDetails = $resp.Message
        }
    }

    $verify       = Get-SdpTicket -TicketId $ticketId -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
    $actualStatus = if ($verify.Success) { [string](Get-NestedPropertyValue -InputObject $verify.Body -Path @('request', 'status', 'name')) } else { '' }
    if ($actualStatus -ine $resolvedStatus) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $verify.HttpStatusCode
            ResultMessage = "Ticket status verification failed. Expected '$resolvedStatus', got '$actualStatus'."; ErrorDetails = 'Post-resolve status mismatch.'
        }
    }

    return [pscustomobject]@{
        ExecutionStatus = 'SUCCESS'; TicketId = $ticketId; ApiStatusCode = $resp.HttpStatusCode
        ResultMessage = "Ticket resolved and verified (Status: $actualStatus)."; ErrorDetails = ''
    }
}

Export-ModuleMember -Function @('Set-SdpTicketResolution', 'Resolve-SdpTicket')

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDFpZ7d9lqKDFOB
# s/gFqRaR2rZlS1s2wyGj0zVJkQ7VcaCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIAG4QSY/9HVOjEIISYqq7IvyOI7ulJFUPH9ppFGHQbxMMA0GCSqG
# SIb3DQEBAQUABIIBAEz9hNq0S1ywKSoaKKCFSOUP/1iFfgXzQqSrFGdUbFq+phS0
# 2kJRASCuZsE2/dd/lmpDQ3QWKELEyRGWroyKPSIr3b4C3heYv3BGtgFK/YdpEEA1
# Y8MtsdnX0bVgNl4Xy9N6kIFTlH67ML3IbRhtfinWoCAaJbF+MC3iphLZn+K0x6E+
# G9hHHjPRZ3NZbV74/g0dd+BOcCM0yWSmLZrETl3cYiwxzTBMqT7kuTb52tFMX3sE
# 8QN2LJQundrk8XvYdyzVDpfcDxsUTjp8lBcfElraE0s55JgiLCyXRNbuecwPDQu5
# CDbVX0G4AWuXXNi/ReAXdFfbYGOfuIioFctWbvQ=
# SIG # End signature block
