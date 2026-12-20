#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter()]
    [switch]$SelfSign,

    [Parameter()]
    [string]$Thumbprint = '',

    [Parameter()]
    [switch]$SetCurrentUserRemoteSigned
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$rootDir = Split-Path -Path $PSScriptRoot -Parent

Write-Host "1. Unblocking downloaded files under: $rootDir" -ForegroundColor Cyan
$allPsFiles = Get-ChildItem -LiteralPath $rootDir -Recurse -File | Where-Object {
    $_.Extension -in @('.ps1', '.psm1', '.psd1')
}
foreach ($file in $allPsFiles) {
    Unblock-File -LiteralPath $file.FullName -ErrorAction SilentlyContinue
}
Write-Host "   Unblocked $($allPsFiles.Count) PowerShell files." -ForegroundColor Green

if ($SetCurrentUserRemoteSigned.IsPresent) {
    try {
        Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned -Force -ErrorAction Stop
        Write-Host '2. CurrentUser ExecutionPolicy set to RemoteSigned.' -ForegroundColor Green
    }
    catch {
        Write-Warning "Could not update CurrentUser ExecutionPolicy (likely enforced by Group Policy): $($_.Exception.Message)"
        Write-Warning 'Use -SelfSign or -Thumbprint to sign all scripts for AllSigned environments.'
    }
}

if ($SelfSign.IsPresent -or -not [string]::IsNullOrWhiteSpace($Thumbprint)) {
    $cert = $null

    if (-not [string]::IsNullOrWhiteSpace($Thumbprint)) {
        $cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert |
            Where-Object { $_.Thumbprint -eq $Thumbprint.Trim() } |
            Select-Object -First 1
        if (-not $cert) {
            throw "Code signing certificate with thumbprint '$Thumbprint' not found in Cert:\CurrentUser\My."
        }
    }
    else {
        $subject = 'CN=ManageEngine-Ticket-Automation Local Signing'
        $cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert |
            Where-Object { $_.Subject -eq $subject -and $_.NotAfter -gt (Get-Date).AddDays(30) } |
            Sort-Object NotAfter -Descending |
            Select-Object -First 1

        if (-not $cert) {
            $cert = New-SelfSignedCertificate `
                -Type CodeSigningCert `
                -Subject $subject `
                -CertStoreLocation Cert:\CurrentUser\My `
                -NotAfter (Get-Date).AddYears(3)
        }

        $cerPath = Join-Path $env:TEMP 'ManageEngine-Ticket-Automation-Signing.cer'
        try {
            Export-Certificate -Cert $cert -FilePath $cerPath -Force | Out-Null
            Import-Certificate -FilePath $cerPath -CertStoreLocation Cert:\CurrentUser\Root | Out-Null
            Import-Certificate -FilePath $cerPath -CertStoreLocation Cert:\CurrentUser\TrustedPublisher | Out-Null
        }
        finally {
            if (Test-Path -LiteralPath $cerPath) {
                Remove-Item -LiteralPath $cerPath -Force -ErrorAction SilentlyContinue
            }
        }
    }

    $signTargets = Get-ChildItem -LiteralPath $rootDir -Recurse -File | Where-Object {
        $_.Extension -in @('.ps1', '.psm1')
    }

    foreach ($target in $signTargets) {
        $sig = Set-AuthenticodeSignature -FilePath $target.FullName -Certificate $cert -HashAlgorithm SHA256
        if ($sig.Status -ne 'Valid') {
            throw "Failed to sign '$($target.FullName)': $($sig.StatusMessage)"
        }
        Write-Host "   Signed: $($target.Name)" -ForegroundColor Green
    }

    Write-Host "Completed signing $($signTargets.Count) files with certificate $($cert.Thumbprint)." -ForegroundColor Green
}

Write-Host "`nEffective Execution Policy:" -ForegroundColor Cyan
Get-ExecutionPolicy -List | Format-Table -AutoSize

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAO2yrydKI3SlrF
# 1MKTuXELlRleVlIx8enDVB7QGnuJy6CCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIDLuAl6+E+6YZlq6AQKOjm2TkpA9JJzldK8qjRA3+n+yMA0GCSqG
# SIb3DQEBAQUABIIBAFnOf2CA/FmzjxPRTcV8D8leXLRB6aC9AjjpSsGPcNzA/lnn
# Zv7ONZB6u7TsJqSbRmS1QK2SnUvKWto4F+r4wAxRqWEwmTjVaMQkjhuUgkIR6S+f
# vmZKygwzpNKdrC839u1ubMNvxUDzf8YXd7ntrojeZpdJVwL3snQ8s6+FryTZy+8v
# 8OkDIDy4U3eD4Et2hLbie9vQ/atGThERlCqvn3nlFS45Y6d6NzQTIND0gOHBfssZ
# GHOh9w0ZzILKRoT4ULHHB3KAT8yTAE3HC43QLI9cgPaWkC4E+z959xwFYC32ToYO
# hyo+h6bJY1uaHGdMRCSN+ykPkaT1iDebfAM8qGw=
# SIG # End signature block
