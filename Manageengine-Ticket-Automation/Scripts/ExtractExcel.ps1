#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter()]
    [string]$ExcelPath = '',

    [Parameter()]
    [string]$WorksheetName = '',

    [Parameter()]
    [string]$OutputDirectory = '',

    [Parameter()]
    [string]$SettingsPath = (Join-Path $PSScriptRoot '..\Config\Settings.psd1')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$moduleDir = Join-Path $PSScriptRoot '..\Modules'
Import-Module ImportExcel -ErrorAction Stop
Import-Module (Join-Path $moduleDir 'Validation.psm1') -Force
Import-Module (Join-Path $moduleDir 'ExcelProcessor.psm1') -Force

$settings = Import-PowerShellDataFile -Path $SettingsPath
$resolved = Resolve-TicketWorkbookPath -ExcelPath $ExcelPath -Settings $settings
$loaded   = Import-TicketWorkbookRows -ExcelPath $resolved.ResolvedPath -ColumnMap $settings.ExcelColumnMap -WorksheetName $WorksheetName

$targetDir = if (-not [string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory
}
elseif ($settings.Paths.ContainsKey('ExtractedDirectory') -and -not [string]::IsNullOrWhiteSpace([string]$settings.Paths.ExtractedDirectory)) {
    [string]$settings.Paths.ExtractedDirectory
}
else {
    Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'extracted'
}

$exported = Export-ExtractedWorkbookData -LoadedWorkbook $loaded -SourcePath $resolved.ResolvedPath -OutputDirectory $targetDir

[pscustomobject]@{
    WorkbookPath      = $resolved.ResolvedPath
    SelectionSource   = $resolved.SelectionSource
    WorksheetName     = $loaded.WorksheetName
    HeaderRowNumber   = $loaded.HeaderRowNumber
    TotalRecords      = $loaded.Records.Count
    JsonOutputPath    = $exported.JsonPath
    CsvOutputPath     = $exported.CsvPath
    Records           = $loaded.Records
} | ConvertTo-Json -Depth 6

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDRL7PNsCRnTWnQ
# y4xW1R88cUXcfx6v9c1sHoXoYeOhuKCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIJuS9/LBOwoK4vfmtfDn/jyiRrZpd4MG/zA15G95Nuk9MA0GCSqG
# SIb3DQEBAQUABIIBADIUa/2hS/xdqG5CUZadbZjVGCEbVVzPdI9olS/BCATv9h2I
# WET0cfW7Bg9Ef88pNPi875eregAglmBWt4eUH9o37Lf9ljfNcE7kEuGn6rspiJ57
# DGXlG5yL4Dg5pMW2MaDXjIQX0hBcDTjBWRW+WQY4c7O61ldWl62mbgoAFusjY4sM
# AVw/B+DAnX0LMl6zPeJSBWjEyr1u+97JBgoNk2JFZlM0h3j/hskObYmDLXPaemQx
# tNp3Sv1/3sZ2g6Rll8d3iHjIjKsxbp717H2+JrQjRhjDDCGeY2kR9pNa4uRWb0xX
# Rf8lKNicq2JYwWQTDftf6glWFMxA3OyDdEx0LPc=
# SIG # End signature block
