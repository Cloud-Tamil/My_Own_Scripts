#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter()]
    [string]$ExcelPath = '',

    [Parameter()]
    [string]$WorksheetName = '',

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

$opHeaderName = if ($settings.ExcelColumnMap.ContainsKey('Operation')) { [string]$settings.ExcelColumnMap['Operation'] } else { 'Operation' }
$inspection   = Get-ExcelWorkbookInspection -ExcelPath $resolved.ResolvedPath -AnchorHeader $opHeaderName
$loaded       = Import-TicketWorkbookRows -ExcelPath $resolved.ResolvedPath -ColumnMap $settings.ExcelColumnMap -WorksheetName $WorksheetName
$hdrCheck     = Test-WorkbookHeaders -ActualHeaders $loaded.Headers -ColumnMap $settings.ExcelColumnMap

$rowIssues = @(foreach ($rec in $loaded.Records) {
    $v = Test-TicketOperationRow -Record $rec -Settings $settings
    if (-not $v.IsValid) {
        [pscustomobject]@{
            RowNumber       = $rec.RowNumber
            Operation       = $rec.Operation
            PendingApproval = $v.PendingApproval
            Errors          = ($v.Errors -join '; ')
        }
    }
})

$sampleParsed = @($loaded.Records | Select-Object -First 5 RowNumber, Operation, Account, TicketId, CreatedDateTime, Subject, Requester, RequesterEmail, Category, Subcategory, Item, Site, Priority, Environment, Technician, Status)

[pscustomobject]@{
    WorkbookPath      = $resolved.ResolvedPath
    SelectionSource   = $resolved.SelectionSource
    SelectedWorksheet = $loaded.WorksheetName
    HeaderRowNumber   = $loaded.HeaderRowNumber
    HeadersValid      = $hdrCheck.IsValid
    MissingHeaders    = $hdrCheck.MissingHeaders
    TotalDataRows     = $loaded.Records.Count
    InvalidRowCount   = $rowIssues.Count
    RowIssues         = $rowIssues
    SampleParsedRows  = $sampleParsed
    Worksheets        = $inspection
} | ConvertTo-Json -Depth 6

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCC6py0aAhKsXAPL
# 2gymt166w3DxAPSEM+CON5YMaMWQ16CCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIGyfhk+iF7IkgMu/O1Ks0tloxCqdCJ9fWq1FKNLXhRlLMA0GCSqG
# SIb3DQEBAQUABIIBAJbUz9M3P1sD9VeS/YdoE518ZMvIFc46eNzCjkWNerK9mDIa
# nP6mI2fYau1lUHiUKTs/buN+BUSh2Ntmh7klhGz6wAswYQTmnSLy7WsRWUaAHlnr
# oLCrGgkjwMvprzSER7RokSKiNEk8b+g15C09CidmYmp5vwe16jEUBNhNgOoPt0nJ
# +QsWavIdS5GBHJjwSd3TMe1xTp0p5RtiZ3JgAvubltkCtZ6qpGuRcs7mTWAWmggX
# UJO1oQq7O/x9Mv3Ne59MxY1Zzgj6r4lVM1N+8kJSUgqPq+AI+Qf7AOkuNU02+6sT
# hN5XnudgB44BhOpOwcVb9dOshXJf+vWcE2h+tXI=
# SIG # End signature block
