#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter()]
    [string]$ExcelPath = '',

    [Parameter()]
    [string]$WorksheetName = '',

    [Parameter()]
    [ValidateSet('CREATE', 'UPDATE_DESCRIPTION', 'ADD_WORKLOG', 'ON_HOLD', 'UPDATE_RESOLUTION', 'RESOLVE', 'CLOSE')]
    [string]$Operation = 'CREATE',

    [Parameter()][string]$Account = '',
    [Parameter()][string]$TicketId = '',
    [Parameter()][string]$CreatedDateTime = '',
    [Parameter()][string]$Requester = '',
    [Parameter()][string]$RequesterEmail = '',
    [Parameter()][string]$Group = '',
    [Parameter()][string]$Mode = '',
    [Parameter()][string]$Category = '',
    [Parameter()][string]$Subcategory = '',
    [Parameter()][string]$Item = '',
    [Parameter()][string]$Site = '',
    [Parameter()][string]$Priority = '',
    [Parameter()][string]$Subject = '',
    [Parameter()][string]$Description = '',
    [Parameter()][string]$Environment = '',
    [Parameter()][string]$Technician = '',
    [Parameter()][string]$WorklogDescription = '',
    [Parameter()][string]$WorklogTime = '',
    [Parameter()][string]$OnHoldReason = '',
    [Parameter()][string]$Status = '',
    [Parameter()][string]$RootCause = '',
    [Parameter()][string]$ResolvedBy = '',
    [Parameter()][string]$Resolution = '',
    [Parameter()][string]$ResolvedDateTime = '',
    [Parameter()][string]$ClosureCode = '',
    [Parameter()][string]$ClosureComments = '',
    [Parameter()][string]$ClosedDateTime = '',
    [Parameter()][string]$Approved = '',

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

$nextRow = if ($loaded.Records.Count -gt 0) {
    ([int]($loaded.Records | Measure-Object -Property RowNumber -Maximum).Maximum) + 1
} else {
    $loaded.HeaderRowNumber + 1
}

$values = @{
    Operation          = $Operation
    Account            = $Account
    TicketId           = $TicketId
    CreatedDateTime    = $CreatedDateTime
    Requester          = $Requester
    RequesterEmail     = $RequesterEmail
    Group              = $Group
    Mode               = $Mode
    Category           = $Category
    Subcategory        = $Subcategory
    Item               = $Item
    Site               = $Site
    Priority           = $Priority
    Subject            = $Subject
    Description        = $Description
    Environment        = $Environment
    Technician         = $Technician
    WorklogDescription = $WorklogDescription
    WorklogTime        = $WorklogTime
    OnHoldReason       = $OnHoldReason
    Status             = $Status
    RootCause          = $RootCause
    ResolvedBy         = $ResolvedBy
    Resolution         = $Resolution
    ResolvedDateTime   = $ResolvedDateTime
    ClosureCode        = $ClosureCode
    ClosureComments    = $ClosureComments
    ClosedDateTime     = $ClosedDateTime
    ApprovalFlag       = $Approved
}

$pkg = Open-ExcelPackage -Path $resolved.ResolvedPath
try {
    $ws = $pkg.Workbook.Worksheets[$loaded.WorksheetName]
    $dim = $ws.Dimension
    $headerIndex = @{}
    for ($c = $dim.Start.Column; $c -le $dim.End.Column; $c++) {
        $h = ([regex]::Replace(([string]$ws.Cells[$loaded.HeaderRowNumber, $c].Text), '\s+', ' ')).Trim()
        if ($h -and -not $headerIndex.ContainsKey($h)) { $headerIndex[$h] = $c }
    }

    $writtenCols = @{}
    foreach ($logicalKey in $values.Keys) {
        $val = [string]$values[$logicalKey]
        if ([string]::IsNullOrWhiteSpace($val)) { continue }
        if ($settings.ExcelColumnMap.ContainsKey($logicalKey)) {
            foreach ($cand in @($settings.ExcelColumnMap[$logicalKey])) {
                $colName = ([regex]::Replace([string]$cand, '\s+', ' ')).Trim()
                if ($colName -and $headerIndex.ContainsKey($colName)) {
                    $colIdx = $headerIndex[$colName]
                    $ws.Cells[$nextRow, $colIdx].Value = $val.Trim()
                    $writtenCols[$colName] = $val.Trim()
                    break
                }
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace([string]$ws.Cells[$nextRow, 1].Formula)) {
        $ws.Cells[$nextRow, 1].Formula = "=IF(B$nextRow="""","""",ROW()-$($loaded.HeaderRowNumber))"
    }

    Close-ExcelPackage -ExcelPackage $pkg
}
catch {
    Close-ExcelPackage -ExcelPackage $pkg -NoSave
    throw
}

[pscustomobject]@{
    WorkbookPath   = $resolved.ResolvedPath
    WorksheetName  = $loaded.WorksheetName
    RowNumber      = $nextRow
    WrittenColumns = $writtenCols
} | ConvertTo-Json -Depth 5

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAJ4Kv99YKDJL0H
# ZFDCOUuZBmfLoQuAmAovypkiBKJybqCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEINApkIh7EhEUPURY7AAMCpyTsOwpdJh/I4LVE2bnYdUsMA0GCSqG
# SIb3DQEBAQUABIIBAJqJg2zJC6oGqh5m+SMnypusFQMI1AuLh+ggdVM7OYncAzxP
# izY/rK7WGwk5eXDOmaBtBepUlo6UPXF4cbjCRAaIzPld0R3HRjE3PzTrrn+Eu5Ru
# We/0T0Bf3zCbRwX8YadJTaneQ+bMsRnbMG8m+rzEN9AicU5LN3Ermsvlobbpiz+C
# 2cBCABz3PbRoHE6H6utD+TC8f/OnxqCMnqMNH6ZFbXF0TNJ0LD9RzsgSb4C+xh0d
# fPVGlMy81OMQhKvgWQoHxP0UJYsSjCwWq4UM2M/kzlBco7ikDLAP/1OPN/tTI7Tq
# gKShfFSZNQXKfp72AEFDgmoREK5HqTyIxkpebbA=
# SIG # End signature block
