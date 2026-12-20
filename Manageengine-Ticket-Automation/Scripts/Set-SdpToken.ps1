#Requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter()]
    [ValidateSet('ProcessEnv', 'UserEnv', 'MachineEnv', 'DpapiFile')]
    [string]$Target = 'DpapiFile',

    [Parameter()]
    [string]$DpapiOutputPath = (Join-Path $PSScriptRoot '..\Config\sdp-token.secret.xml'),

    [Parameter()]
    [string]$EnvVarName = 'SDP_API_TOKEN',

    [Parameter()]
    [System.Security.SecureString]$SecureToken = $null
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ($null -eq $SecureToken) {
    Write-Host "Saving ManageEngine SDP API token (Target: $Target)..." -ForegroundColor Cyan
    $SecureToken = Read-Host -Prompt "Enter value for $EnvVarName (input hidden)" -AsSecureString
}

$plain = ([System.Net.NetworkCredential]::new('', $SecureToken).Password).Trim()

if ([string]::IsNullOrWhiteSpace($plain)) {
    throw "No token entered for '$EnvVarName'. Operation cancelled without modifying stored credentials."
}

$trimmedSecure = ConvertTo-SecureString -String $plain -AsPlainText -Force

switch ($Target) {
    'DpapiFile' {
        $parent = Split-Path -Path $DpapiOutputPath -Parent
        if ($parent -and -not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
        Export-Clixml -LiteralPath $DpapiOutputPath -InputObject $trimmedSecure
        Write-Host "Token encrypted via Windows DPAPI for current user at: $DpapiOutputPath" -ForegroundColor Green
    }
    'ProcessEnv' {
        [Environment]::SetEnvironmentVariable($EnvVarName, $plain, 'Process')
        Write-Host "Environment variable '$EnvVarName' set for current session." -ForegroundColor Green
    }
    'UserEnv' {
        [Environment]::SetEnvironmentVariable($EnvVarName, $plain, 'User')
        [Environment]::SetEnvironmentVariable($EnvVarName, $plain, 'Process')
        Write-Host "User environment variable '$EnvVarName' saved securely." -ForegroundColor Green
    }
    'MachineEnv' {
        [Environment]::SetEnvironmentVariable($EnvVarName, $plain, 'Machine')
        [Environment]::SetEnvironmentVariable($EnvVarName, $plain, 'Process')
        Write-Host "Machine environment variable '$EnvVarName' saved securely." -ForegroundColor Green
    }
}

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBeBg1F4NlUyYUI
# Gwi7pxEWusCS52ZLaHcKjibq0P3Ah6CCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEILIYmi2y+ZS7smH6qxOhBd4YsZalMRtDxN1LIBaVlnqlMA0GCSqG
# SIb3DQEBAQUABIIBADgzTTncMdGkc/LB+RhGVrY5zE6qmlKKryG6qAjRLAfWuI3F
# Nz9cEvkxkztYPFpSf9Pvl2q2fsAfyjvypTI+AaLcIDqHUotDztbbJMt2Edw8Dbc4
# h+hsoTcMXB5d0AzLjuL7kUsctmDDpba+1cElMorDPTCmc2xwLtNqp8V2MpBpf04F
# hBa7Rh9CJTzjeh4yGBzPX2AeGNJO6WjDjBX7+JbwkxX/aKf/T3ehusSbc+0r82/Q
# F7ZRNig3dFsCslp2GQWcjYSYbCuslvUw+DFBBOQFEHmHWSelBtZeMU3VbAyAC1XL
# BaOfl+P2l3UB/WJoFuJ24pcGu3dngjim+aewi5E=
# SIG # End signature block
