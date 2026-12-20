#Requires -Version 7.0
Set-StrictMode -Version Latest

function Get-NestedClosureProperty {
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

function Close-SdpTicket {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][pscustomobject]$Record,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null
    )

    $ticketId     = ([string]$Record.TicketId).Trim()
    $closedStatus = ([string]$Settings.Operations.ClosedStatusName).Trim()

    $existing = Get-SdpTicket -TicketId $ticketId -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
    if (-not $existing.Success) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $existing.HttpStatusCode
            ResultMessage = "Ticket $ticketId cannot be retrieved for closure validation."; ErrorDetails = $existing.Message
        }
    }

    $currentStatus = [string](Get-NestedClosureProperty -InputObject $existing.Body -Path @('request', 'status', 'name'))
    if ($currentStatus -ieq $closedStatus) {
        return [pscustomobject]@{
            ExecutionStatus = 'SKIPPED'; TicketId = $ticketId; ApiStatusCode = 200
            ResultMessage = "Ticket $ticketId is already in '$currentStatus' status."; ErrorDetails = ''
        }
    }

    if ($Settings.Operations.RequireResolutionBeforeClose) {
        $existingResContent = [string](Get-NestedClosureProperty -InputObject $existing.Body -Path @('request', 'resolution', 'content'))
        if ([string]::IsNullOrWhiteSpace($existingResContent)) {
            $resCheck = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' `
                -EndpointPath ($Settings.Endpoints.Resolutions -f $ticketId) -SecureToken $SecureToken -Idempotent `
                -RowNumber $Record.RowNumber -Operation 'CHECK_RESOLUTION' -TicketId $ticketId
            if ($resCheck.Success) {
                $existingResContent = [string](Get-NestedClosureProperty -InputObject $resCheck.Body -Path @('resolution', 'content'))
            }
        }

        if ([string]::IsNullOrWhiteSpace($existingResContent)) {
            if (-not [string]::IsNullOrWhiteSpace([string]$Record.Resolution)) {
                $resUpdate = Set-SdpTicketResolution -Record $Record -Settings $Settings -SecureToken $SecureToken
                if ($resUpdate.ExecutionStatus -ne 'SUCCESS') { return $resUpdate }
            }
            else {
                return [pscustomobject]@{
                    ExecutionStatus = 'VALIDATION_FAILED'; TicketId = $ticketId; ApiStatusCode = 0
                    ResultMessage = 'Closure blocked: ticket has no resolution and Excel Resolution column is empty.'
                    ErrorDetails  = 'RequireResolutionBeforeClose policy enforced.'
                }
            }
        }
    }

    $closureCode     = if (-not [string]::IsNullOrWhiteSpace([string]$Record.ClosureCode)) { ([string]$Record.ClosureCode).Trim() } else { [string]$Settings.Operations.DefaultClosureCode }
    $closureComments = if (-not [string]::IsNullOrWhiteSpace([string]$Record.ClosureComments)) { ([string]$Record.ClosureComments).Trim() } else { 'Closed via approved automation workflow.' }

    $closeEndpoint  = $Settings.Endpoints.CloseRequest -f $ticketId
    $statusEndpoint = $Settings.Endpoints.RequestById -f $ticketId

    $closeResp = $null

    if (-not $Settings.Endpoints.UseStatusUpdateClose) {
        # 1. Standard SDP v3 PUT /api/v3/requests/{id}/close
        $closePayload = @{
            request = @{
                closure_info = @{
                    closure_comments         = $closureComments
                    closure_code             = @{ name = $closureCode }
                    requester_ack_resolution = $true
                }
            }
        }
        $closeResp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $closeEndpoint `
            -InputData $closePayload -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'CLOSE' -TicketId $ticketId

        # 2. Retry /close without closure_code / requester_ack_resolution if SDP rejects those fields
        if (-not $closeResp.Success -and $closeResp.HttpStatusCode -eq 400 -and ($closeResp.Message -match 'closure_code|requester_ack|closure_info')) {
            $closeResp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $closeEndpoint `
                -InputData @{ request = @{ closure_info = @{ closure_comments = $closureComments } } } `
                -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'CLOSE' -TicketId $ticketId
        }
    }

    # 3. Fallback to PUT /api/v3/requests/{id} with status = Closed + closure_info / status_change_comments
    if ($null -eq $closeResp -or -not $closeResp.Success) {
        $statusPayload = @{
            request = @{
                status                 = @{ name = $closedStatus }
                status_change_comments = $closureComments
                closure_info           = @{ closure_comments = $closureComments; closure_code = @{ name = $closureCode } }
            }
        }
        $closeResp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $statusEndpoint `
            -InputData $statusPayload -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'CLOSE' -TicketId $ticketId

        # 4. Minimal fallback: status = Closed + status_change_comments only (or status only)
        if (-not $closeResp.Success -and $closeResp.HttpStatusCode -eq 400) {
            $closeResp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $statusEndpoint `
                -InputData @{ request = @{ status = @{ name = $closedStatus }; status_change_comments = $closureComments } } `
                -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'CLOSE' -TicketId $ticketId
        }
        if (-not $closeResp.Success -and $closeResp.HttpStatusCode -eq 400 -and ($closeResp.Message -match 'status_change_comments')) {
            $closeResp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $statusEndpoint `
                -InputData @{ request = @{ status = @{ name = $closedStatus } } } `
                -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'CLOSE' -TicketId $ticketId
        }
    }

    if (-not $closeResp.Success) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $closeResp.HttpStatusCode
            ResultMessage = 'Ticket closure failed.'; ErrorDetails = $closeResp.Message
        }
    }

    $verify      = Get-SdpTicket -TicketId $ticketId -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
    $finalStatus = if ($verify.Success) { [string](Get-NestedClosureProperty -InputObject $verify.Body -Path @('request', 'status', 'name')) } else { '' }
    if ($finalStatus -ine $closedStatus) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $verify.HttpStatusCode
            ResultMessage = "Closure verification failed. Expected '$closedStatus', got '$finalStatus'."; ErrorDetails = 'Final status mismatch after close.'
        }
    }

    return [pscustomobject]@{
        ExecutionStatus = 'SUCCESS'; TicketId = $ticketId; ApiStatusCode = $closeResp.HttpStatusCode
        ResultMessage = "Ticket closed and verified (Status: $finalStatus)."; ErrorDetails = ''
    }
}

Export-ModuleMember -Function @('Close-SdpTicket')

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBsJzIuEmHbBDbH
# mXWYDVf3z/+DOOzTS8QM3dPZ4kZNIKCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIBWlNzg4LkthRWCws0Eq32p9nfx/R+oIegFrE6jP+9yZMA0GCSqG
# SIb3DQEBAQUABIIBAGI5PAbwVOiA5ayCasrgPcqDKhp2X4PE+KaTNCoR+umINSLQ
# 4/jO9OQ/tLOo+vSOP82N6Ne5uR2EXS+/UiDBNL8/DWyGtycrkCvAOrTg4Np1wyhW
# RvdNC1JkEBIULNS47euGNhVB/pXJlYHLSo1HZgsXw04Po4K5O2WTME7JfnxEMz4Q
# UIT7+uroG+dvJw/j9t4KHD0nmFO5cglwTOC05aMmCVrlgPBVFotfpU5FZYkT7Cfc
# ksyy+PtPLZeQ79du1paOISCUD4MrtDb9MciD5UxADImRAkWEab02syPPZdXTcWyM
# f2AIVgyAWARq2ZJs6fOSyHodaVKUZQwAoQPA2Jg=
# SIG # End signature block
