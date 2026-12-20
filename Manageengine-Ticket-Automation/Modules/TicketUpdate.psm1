#Requires -Version 7.0
Set-StrictMode -Version Latest

function ConvertTo-PlainNormalizedText {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )

    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    $decoded = [System.Net.WebUtility]::HtmlDecode($Text)
    $noTags  = [regex]::Replace($decoded, '<[^>]+>', ' ')
    return ([regex]::Replace($noTags, '\s+', ' ')).Trim()
}

function Get-SdpTicket {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$TicketId,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null,
        [Parameter()][Nullable[int]]$RowNumber = $null
    )

    $endpoint = $Settings.Endpoints.RequestById -f $TicketId
    return Invoke-SdpApiRequest -Settings $Settings -Method 'GET' -EndpointPath $endpoint `
        -SecureToken $SecureToken -Idempotent -RowNumber $RowNumber -Operation 'GET_TICKET' -TicketId $TicketId
}

function Set-SdpTicketDescription {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][pscustomobject]$Record,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null
    )

    $ticketId = $Record.TicketId
    $existing = Get-SdpTicket -TicketId $ticketId -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
    if (-not $existing.Success) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $existing.HttpStatusCode
            ResultMessage = "Ticket $ticketId could not be retrieved before update."; ErrorDetails = $existing.Message
        }
    }

    $endpoint   = $Settings.Endpoints.RequestById -f $ticketId
    $updateResp = Invoke-SdpApiRequest -Settings $Settings -Method 'PUT' -EndpointPath $endpoint `
        -InputData @{ request = @{ description = $Record.Description } } -SecureToken $SecureToken -Idempotent `
        -RowNumber $Record.RowNumber -Operation 'UPDATE_DESCRIPTION' -TicketId $ticketId

    if (-not $updateResp.Success) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $updateResp.HttpStatusCode
            ResultMessage = 'Description update failed.'; ErrorDetails = $updateResp.Message
        }
    }

    $verifyResp = Get-SdpTicket -TicketId $ticketId -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
    $reqProp    = if ($verifyResp.Success -and $null -ne $verifyResp.Body) { $verifyResp.Body.PSObject.Properties['request'] } else { $null }
    $reqObj     = if ($null -ne $reqProp) { $reqProp.Value } else { $null }
    $descProp   = if ($null -ne $reqObj) { $reqObj.PSObject.Properties['description'] } else { $null }
    $rawDesc    = if ($null -ne $descProp -and $null -ne $descProp.Value) { [string]$descProp.Value } else { '' }

    $actualNorm   = ConvertTo-PlainNormalizedText -Text $rawDesc
    $expectedNorm = ConvertTo-PlainNormalizedText -Text $Record.Description

    if (-not $verifyResp.Success -or [string]::IsNullOrWhiteSpace($actualNorm) -or ($actualNorm.IndexOf($expectedNorm, [System.StringComparison]::OrdinalIgnoreCase) -lt 0)) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = $ticketId; ApiStatusCode = $verifyResp.HttpStatusCode
            ResultMessage = 'Update response returned success, but post-update description verification failed.'
            ErrorDetails  = 'Verification mismatch on description.'
        }
    }

    return [pscustomobject]@{
        ExecutionStatus = 'SUCCESS'; TicketId = $ticketId; ApiStatusCode = $updateResp.HttpStatusCode
        ResultMessage = 'Ticket description updated and verified.'; ErrorDetails = ''
    }
}

Export-ModuleMember -Function @('Get-SdpTicket', 'Set-SdpTicketDescription')

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCVQQHMIIulG9A3
# Mhj+IejEqRzFhpt4WUZ9ioYbMQCbY6CCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIHMjZ6JK5c52eYDQQ/46dRtfqBJAtSbXNSYM0gpiTTa3MA0GCSqG
# SIb3DQEBAQUABIIBABdKVnXyk9n9Z2WnUIta1oTVcsttyZtIgDUZVjmJrEoQK7be
# Q3zI1Fe4I4Hp9K9EmFfUcIvaUtvJP/M+phPPu+x2WucyB3hgDvvkBEP0Sjd3pFWx
# L+/GGkdnHjoIhG+ZDiq7ts9gKsXqRPxMcFFNV5CyQvaJihhwSbGl6tKcNWuvzBIT
# JnEps5eaRFqW+vF+rgSyMfjU6iYtrtJxvzwVEJrZX9J73PX821xkhihKkViw0M5+
# 9n8Q3WsMdV3VLplJdg+PPbcVwrfqVmE64OCFYzIcJ5fdiZcltoDfUM9smnFV9h8x
# 8qH9Lzot/vTRhWm/kNMiymgC15WAGSVd9M9BU7k=
# SIG # End signature block
