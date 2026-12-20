#Requires -Version 7.0
Set-StrictMode -Version Latest

function Get-SdpApiToken {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [hashtable]$EnvironmentConfig
    )

    $envVarName = $EnvironmentConfig.AuthTokenEnvVar
    if ([string]::IsNullOrWhiteSpace($envVarName)) {
        $envVarName = 'SDP_API_TOKEN'
    }

    $rawToken = [Environment]::GetEnvironmentVariable($envVarName, 'Process')
    if ([string]::IsNullOrWhiteSpace($rawToken)) {
        $rawToken = [Environment]::GetEnvironmentVariable($envVarName, 'User')
    }
    if ([string]::IsNullOrWhiteSpace($rawToken)) {
        $rawToken = [Environment]::GetEnvironmentVariable($envVarName, 'Machine')
    }

    if (-not [string]::IsNullOrWhiteSpace($rawToken)) {
        return (ConvertTo-SecureString -String $rawToken.Trim() -AsPlainText -Force)
    }

    $encPath = $EnvironmentConfig.EncryptedTokenPath
    if ([string]::IsNullOrWhiteSpace($encPath)) {
        $defaultDpapi = Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'Config\sdp-token.secret.xml'
        if (Test-Path -LiteralPath $defaultDpapi -PathType Leaf) {
            $encPath = $defaultDpapi
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($encPath) -and (Test-Path -LiteralPath $encPath)) {
        $imported = Import-Clixml -LiteralPath $encPath
        if ($imported -is [System.Security.SecureString]) {
            return $imported
        }
        throw "Encrypted token file '$encPath' does not contain a valid SecureString."
    }

    throw "ManageEngine API token not found. Run '.\Run-Automation.cmd set-token -Target DpapiFile' or '-Target UserEnv'."
}

function ConvertFrom-SecureToken {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Security.SecureString]$SecureToken
    )

    $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureToken)
    try {
        return [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    }
    finally {
        [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
}

function Get-SdpAuthHeaders {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [hashtable]$EnvironmentConfig,

        [Parameter()]
        [System.Security.SecureString]$SecureToken
    )

    if (-not $SecureToken) {
        $SecureToken = Get-SdpApiToken -EnvironmentConfig $EnvironmentConfig
    }

    $plainToken = ConvertFrom-SecureToken -SecureToken $SecureToken
    if ([string]::IsNullOrWhiteSpace($plainToken)) {
        throw 'Resolved ManageEngine API token is empty.'
    }

    $accept = if ($EnvironmentConfig.AcceptHeader) {
        $EnvironmentConfig.AcceptHeader
    }
    else {
        'application/vnd.manageengine.sdp.v3+json'
    }

    return @{
        'authtoken' = $plainToken
        'Accept'    = $accept
    }
}

function Save-SdpEncryptedToken {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$OutputPath
    )

    $secure = Read-Host -Prompt 'Enter ManageEngine ServiceDesk Plus API Token (input hidden)' -AsSecureString
    $parent = Split-Path -Path $OutputPath -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    Export-Clixml -LiteralPath $OutputPath -InputObject $secure
    Write-Output "Token encrypted via Windows DPAPI for current user identity at: $OutputPath"
}

Export-ModuleMember -Function @(
    'Get-SdpApiToken',
    'Get-SdpAuthHeaders',
    'Save-SdpEncryptedToken'
)

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDjdWTK6kkhxzrM
# h7tZoDLDt6qvAQ6xanViJ0ec5EqjJKCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIIK2eO229zSf0t6EIKaXaA2UHnCmJ+nr1qJND+OLQdBjMA0GCSqG
# SIb3DQEBAQUABIIBACgeWqmk9nhMnssO2ULJzFFcxiCXaeMrqUTXttyJ8qeIm4+g
# aqC9nFUK8dn0m0TUmWzTW1KNAg5/vRvLyaJLisuavJyM68EEOUNRFCIMITikSLAA
# s034q+zC+AYTs6W0e1eb73QSyFSgmmd3MIVFkrjM+XfSRc5DOZ1/JwrD6LDoJT37
# Xds4fets38f+Eu6L0zXte3BB7B3LMxYtfF0N7eBDkOHP7NvmWCdZf7QNNK42VJyT
# Rp18RvdNPFzBRWwrKlwEM+ttA3JaF4dtJaCIc5Q4k9kECyEj9AC5qSjbpxJZLnLm
# 2j7NdLzFjO1wr5G1vVvE0C0jyK60D2Ac3ps36yQ=
# SIG # End signature block
