#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter()]
    [string]$SettingsPath = (Join-Path $PSScriptRoot '..\Config\Settings.psd1'),

    [Parameter()]
    [string]$LoggingConfigPath = (Join-Path $PSScriptRoot '..\Config\LoggingConfig.psd1')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$moduleDir = Join-Path $PSScriptRoot '..\Modules'
Import-Module (Join-Path $moduleDir 'Logging.psm1') -Force
Import-Module (Join-Path $moduleDir 'Authentication.psm1') -Force
Import-Module (Join-Path $moduleDir 'ApiClient.psm1') -Force

$settings = Import-PowerShellDataFile -Path $SettingsPath
$logCfg   = Import-PowerShellDataFile -Path $LoggingConfigPath
Initialize-AutomationLogger -LogDirectory $settings.Paths.LogDirectory -LoggingConfig $logCfg | Out-Null

$token = Get-SdpApiToken -EnvironmentConfig $settings.Environment
$probe = Invoke-SdpApiRequest -Settings $settings -Method 'GET' -EndpointPath $settings.Endpoints.Requests `
    -InputData @{ list_info = @{ row_count = 1; start_index = 1 } } -SecureToken $token -Idempotent -Operation 'TEST_CONNECTION'

if ($probe.Success) {
    [pscustomobject]@{
        Connected      = $true
        InstanceUrl    = $settings.Environment.InstanceUrl
        HttpStatusCode = $probe.HttpStatusCode
        SdpStatusCode  = $probe.SdpStatusCode
        DurationMs     = $probe.DurationMs
    }
    exit 0
}
else {
    Write-Error "Connection failed (HTTP $($probe.HttpStatusCode)): $($probe.Message)"
    exit 1
}

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCATdZjL131MTMd0
# 9iM8KF3tvSeCXhKSoTHxYSKzW4LzlqCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIHwDyhnSDPskPF2WxJyJfrMvWTTyCatVM6LrKhrSHwZBMA0GCSqG
# SIb3DQEBAQUABIIBAEJcXrjsh7S9uhE6jCrDzdOZQGO+wh5XItrO1Cgs8VBS4PD4
# FZZAxtYNpL9nK/MY2cFZYFUGA4GNBt6dibJAamHsl4kMKsAVy6MfYOiU/Mce/4Sg
# 0K7zC28CStieJsG7m3oB9OB4wyNv86w3VH77UswGhGFTYza1k4WW3HiNoygtLenB
# NIvcxXR+TprV1zzLAxQ05y8SJKCymsdDwh8+qBKqO5EIInaFETLpp3YIitSsMb2w
# vD7w+dI6YbP3DigbiF7sQ//ckqKYtEb6XQepmXpDeQkIrXAi+TSRPtW8cJs16FVa
# 6Yzk7IYxauGjZmcgTVQGV9K1KtbWxgIQjRW0lQo=
# SIG # End signature block
