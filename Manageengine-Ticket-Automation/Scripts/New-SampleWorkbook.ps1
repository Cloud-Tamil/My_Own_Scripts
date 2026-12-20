#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter()]
    [string]$OutputPath = 'C:\Users\1003795\Downloads\Ticket_Tracker\MyTickets_Template.xlsx',

    [Parameter()]
    [int]$TemplateRows = 200
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module ImportExcel -ErrorAction Stop

$dir = Split-Path -Path $OutputPath -Parent
if ($dir -and -not (Test-Path -LiteralPath $dir)) {
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
}

if (Test-Path -LiteralPath $OutputPath) {
    Remove-Item -LiteralPath $OutputPath -Force
}

# Creates a clean blank template matching the exact 29-column MyTickets.xlsx schema (zero fake/testing data)
$headers = @(
    'S.No', 'Operation', 'Account', 'Ticket_ID', 'Created Date & Time',
    'Requester', 'Requester_Email', 'Category', 'Subcategory', 'Item',
    'Site', 'Priority', 'Subject', 'Description', 'Environment',
    'Technician', 'Worklog_Description', 'Worklog_Time', 'OnHold_Reason',
    'Status', 'Root Cause', 'Ticket Resolved By', 'Resolution',
    'Resolved Date & Time', 'Closure_Code', 'Closure_Comments',
    'Closed Date & Time', 'Approved', 'Row Check (auto)'
)

$pkg = Open-ExcelPackage -Path $OutputPath -Create
try {
    $ws = Add-Worksheet -ExcelPackage $pkg -WorksheetName 'SDP Operations'
    $ws.Cells[1, 1].Value = 'SDP TICKET OPERATIONS SHEET'
    $ws.Cells[1, 1].Style.Font.Bold = $true
    $ws.Cells[1, 1].Style.Font.Size = 13

    for ($c = 0; $c -lt $headers.Count; $c++) {
        $ws.Cells[2, ($c + 1)].Value = $headers[$c]
        $ws.Cells[2, ($c + 1)].Style.Font.Bold = $true
    }

    # Fixed S.No formula: Header is Row 2, so data starts at Row 3 => ROW()-2 (fixes ROW()-4 bug in original workbook)
    for ($r = 3; $r -lt (3 + $TemplateRows); $r++) {
        $ws.Cells[$r, 1].Formula = "=IF(B$r="""","""",ROW()-2)"
    }

    $ws.View.FreezePanes(3, 1)
    $ws.Cells[$ws.Dimension.Address].AutoFitColumns()
    Close-ExcelPackage -ExcelPackage $pkg
}
catch {
    Close-ExcelPackage -ExcelPackage $pkg -NoSave
    throw
}

Write-Output "Clean blank SDP Operations template (no testing data) generated at: $OutputPath"

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDQd+vWvIpEk8r8
# uST5Eyw+9L5+fnewCCDn+urNo4O45KCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIGG4DxQclL5rRhIBoZgYGg4whdegO79PKZWmCJmE1Kt4MA0GCSqG
# SIb3DQEBAQUABIIBAD0UxP+czPtrWppE+bhVAaP4Lctvfqc18lqtG0mpB/JUOA1J
# u/T+QE2/38BjTPoLpKILwghS+5+YECTV/RPVYfo32Kn+rJ1Vxfhjl3T3+oqmcx3v
# qctOlLap58vWYvop6fmP2oOOYy8KcfioKCDL6QmJDx5CG8tuQrRPpaZ2bGh+ZbB2
# 1/Pyms54irTCqCHEwETgNX0IONbrL/w1HA4OmVcfrED4dwUIWIQaEEUUbBvMlzQ6
# g7k/P9Gs27llyMs/rQZYit3UqLTSIipwmjrj8JVjZ7pzjy6NwL6ce8IhlPRoWmcn
# uSWOAGMPexClgxTQK+cWLCN68Uj/2Ti2TTuITVA=
# SIG # End signature block
