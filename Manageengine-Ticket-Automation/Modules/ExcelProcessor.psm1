#Requires -Version 7.0
Set-StrictMode -Version Latest

function Copy-ExcelToTempSnapshot {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$SourcePath
    )

    if (-not (Test-Path -LiteralPath $SourcePath -PathType Leaf)) {
        throw "Workbook not found: $SourcePath"
    }

    $ext = [System.IO.Path]::GetExtension($SourcePath)
    $tempFile = Join-Path ([System.IO.Path]::GetTempPath()) ("sdp-excel-snapshot-" + [guid]::NewGuid().ToString('N') + $ext)

    # Open with FileShare.ReadWrite so reading succeeds even when the file is open in Microsoft Excel
    $srcStream = [System.IO.FileStream]::new(
        $SourcePath,
        [System.IO.FileMode]::Open,
        [System.IO.FileAccess]::Read,
        [System.IO.FileShare]::ReadWrite
    )
    try {
        $dstStream = [System.IO.FileStream]::new(
            $tempFile,
            [System.IO.FileMode]::Create,
            [System.IO.FileAccess]::Write,
            [System.IO.FileShare]::None
        )
        try {
            $srcStream.CopyTo($dstStream)
        }
        finally {
            $dstStream.Dispose()
        }
    }
    finally {
        $srcStream.Dispose()
    }

    return $tempFile
}

function Find-HeaderRowIndex {
    param(
        [Parameter(Mandatory)]
        $Worksheet,

        [Parameter()]
        [string]$AnchorHeader = 'Operation'
    )

    if ($null -eq $Worksheet -or $null -eq $Worksheet.Dimension) { return $null }
    $d = $Worksheet.Dimension
    $maxScanRow = [math]::Min($d.End.Row, $d.Start.Row + 9)
    for ($r = $d.Start.Row; $r -le $maxScanRow; $r++) {
        for ($c = $d.Start.Column; $c -le $d.End.Column; $c++) {
            $cellText = ([string]$Worksheet.Cells[$r, $c].Text).Trim()
            if ($cellText -ieq $AnchorHeader) {
                return $r
            }
        }
    }
    return $null
}

function Resolve-TicketWorkbookPath {
    [CmdletBinding()]
    param(
        [Parameter()]
        [AllowEmptyString()]
        [string]$ExcelPath = '',

        [Parameter(Mandatory)]
        [hashtable]$Settings
    )

    $inputDir = [string]$Settings.Paths.InputDirectory
    $allowBase = [string]$Settings.Operations.AllowlistBaseDirectory
    $projectRoot = Split-Path -Path $PSScriptRoot -Parent
    $allowedBases = @($allowBase, $projectRoot) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique

    $candidatePath = ''
    $selectionSource = ''

    if (-not [string]::IsNullOrWhiteSpace($ExcelPath)) {
        $trimmed = $ExcelPath.Trim()
        if ([System.IO.Path]::IsPathRooted($trimmed)) {
            $candidatePath = $trimmed
        }
        elseif (Test-Path -LiteralPath (Join-Path $projectRoot $trimmed) -PathType Leaf) {
            $candidatePath = Join-Path $projectRoot $trimmed
        }
        else {
            $candidatePath = Join-Path $inputDir $trimmed
        }
        $selectionSource = 'ExplicitParameter'
    }
    elseif ($Settings.Paths.ContainsKey('DefaultExcelFile') -and -not [string]::IsNullOrWhiteSpace([string]$Settings.Paths.DefaultExcelFile)) {
        $defaultFile = ([string]$Settings.Paths.DefaultExcelFile).Trim()
        if ([System.IO.Path]::IsPathRooted($defaultFile)) {
            $candidatePath = $defaultFile
        }
        elseif (Test-Path -LiteralPath (Join-Path $projectRoot $defaultFile) -PathType Leaf) {
            $candidatePath = Join-Path $projectRoot $defaultFile
        }
        else {
            $candidatePath = Join-Path $inputDir $defaultFile
        }
        $selectionSource = 'SettingsDefaultExcelFile'
    }
    else {
        $latestWorkbook = $null
        if (Test-Path -LiteralPath $inputDir -PathType Container) {
            $latestWorkbook = Get-ChildItem -LiteralPath $inputDir -File -ErrorAction Stop |
                Where-Object {
                    $_.Extension -in @('.xlsx', '.xlsm') -and
                    -not $_.Name.StartsWith('~$') -and
                    -not $_.Name.StartsWith('ExecutionReport-', [System.StringComparison]::OrdinalIgnoreCase)
                } |
                Sort-Object LastWriteTime -Descending |
                Select-Object -First 1
        }

        if ($null -ne $latestWorkbook) {
            $candidatePath = $latestWorkbook.FullName
            $selectionSource = 'AutoLatestInInputDirectory'
        }
        elseif (Test-Path -LiteralPath (Join-Path $projectRoot 'MyTickets.xlsx') -PathType Leaf) {
            $candidatePath = Join-Path $projectRoot 'MyTickets.xlsx'
            $selectionSource = 'ProjectRootFallbackWorkbook'
        }
        else {
            throw "No .xlsx or .xlsm ticket workbook found in '$inputDir' or '$projectRoot'. Place your Excel file there or pass -ExcelPath."
        }
    }

    $pathCheck = Test-SafeExcelPath -FilePath $candidatePath -AllowedBaseDirectories $allowedBases
    if (-not $pathCheck.IsValid) {
        throw "Excel path validation failed ($selectionSource): $($pathCheck.Reason)"
    }

    return [pscustomobject]@{
        ResolvedPath    = $pathCheck.ResolvedPath
        SelectionSource = $selectionSource
    }
}

function Get-ExcelWorkbookInspection {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ExcelPath,

        [Parameter()]
        [string]$AnchorHeader = 'Operation'
    )

    $snapshotPath = Copy-ExcelToTempSnapshot -SourcePath $ExcelPath
    try {
        $pkg = Open-ExcelPackage -Path $snapshotPath
        try {
            $sheets = @()
            foreach ($ws in $pkg.Workbook.Worksheets) {
                $dim = $ws.Dimension
                if ($null -eq $dim) {
                    $sheets += [pscustomobject]@{
                        WorksheetName   = $ws.Name
                        HeaderRowNumber = $null
                        RowCount        = 0
                        ColumnCount     = 0
                        Headers         = @()
                    }
                    continue
                }

                $hdrRow = Find-HeaderRowIndex -Worksheet $ws -AnchorHeader $AnchorHeader
                $scanRow = if ($null -ne $hdrRow) { $hdrRow } else { $dim.Start.Row }
                $hdrs = @()
                for ($c = $dim.Start.Column; $c -le $dim.End.Column; $c++) {
                    $h = ([string]$ws.Cells[$scanRow, $c].Text).Trim()
                    if (-not [string]::IsNullOrWhiteSpace($h)) { $hdrs += $h }
                }

                $sheets += [pscustomobject]@{
                    WorksheetName   = $ws.Name
                    HeaderRowNumber = $hdrRow
                    RowCount        = $dim.Rows
                    ColumnCount     = $dim.Columns
                    Headers         = $hdrs
                }
            }
            return $sheets
        }
        finally {
            Close-ExcelPackage -ExcelPackage $pkg -NoSave
        }
    }
    finally {
        if (Test-Path -LiteralPath $snapshotPath) {
            Remove-Item -LiteralPath $snapshotPath -Force -ErrorAction SilentlyContinue
        }
    }
}

function Import-TicketWorkbookRows {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ExcelPath,

        [Parameter(Mandatory)]
        [hashtable]$ColumnMap,

        [Parameter()]
        [string]$WorksheetName = ''
    )

    $snapshotPath = Copy-ExcelToTempSnapshot -SourcePath $ExcelPath
    try {
        $pkg = Open-ExcelPackage -Path $snapshotPath
        try {
            $opHeaderName = if ($ColumnMap.ContainsKey('Operation') -and -not [string]::IsNullOrWhiteSpace([string]$ColumnMap['Operation'])) {
                [string]$ColumnMap['Operation']
            } else {
                'Operation'
            }

            $ws = $null
            $headerRow = $null

            if ([string]::IsNullOrWhiteSpace($WorksheetName)) {
                foreach ($candidate in $pkg.Workbook.Worksheets) {
                    $foundRow = Find-HeaderRowIndex -Worksheet $candidate -AnchorHeader $opHeaderName
                    if ($null -ne $foundRow) {
                        $ws = $candidate
                        $headerRow = $foundRow
                        break
                    }
                }
                if ($null -eq $ws) {
                    $ws = $pkg.Workbook.Worksheets | Select-Object -First 1
                }
            }
            else {
                $ws = $pkg.Workbook.Worksheets[$WorksheetName]
                if ($null -ne $ws) {
                    $headerRow = Find-HeaderRowIndex -Worksheet $ws -AnchorHeader $opHeaderName
                }
            }

            if ($null -eq $ws) {
                throw "Worksheet '$WorksheetName' was not found in '$ExcelPath'."
            }

            $dim = $ws.Dimension
            if ($null -eq $dim) {
                return [pscustomobject]@{ WorksheetName = $ws.Name; HeaderRowNumber = $null; Headers = @(); Records = @() }
            }

            if ($null -eq $headerRow) {
                $headerRow = $dim.Start.Row
            }

            $headerIndex = @{}
            $headers = @()
            for ($c = $dim.Start.Column; $c -le $dim.End.Column; $c++) {
                $h = ([regex]::Replace(([string]$ws.Cells[$headerRow, $c].Text), '\s+', ' ')).Trim()
                if (-not [string]::IsNullOrWhiteSpace($h)) {
                    $headers += $h
                    if (-not $headerIndex.ContainsKey($h)) {
                        $headerIndex[$h] = $c
                    }
                }
            }

            if ($dim.End.Row -le $headerRow) {
                return [pscustomobject]@{ WorksheetName = $ws.Name; HeaderRowNumber = $headerRow; Headers = $headers; Records = @() }
            }

            $records = [System.Collections.Generic.List[object]]::new()
            for ($r = ($headerRow + 1); $r -le $dim.End.Row; $r++) {
                $rowHasData = [ref]$false
                $getColVal = {
                    param([string]$LogicalKey, [bool]$CountsAsOperational = $true)
                    if (-not $ColumnMap.ContainsKey($LogicalKey)) { return '' }
                    $candidates = @($ColumnMap[$LogicalKey])
                    foreach ($cand in $candidates) {
                        $colName = ([regex]::Replace([string]$cand, '\s+', ' ')).Trim()
                        if ($colName -and $headerIndex.ContainsKey($colName)) {
                            $cell = $ws.Cells[$r, $headerIndex[$colName]]
                            $val = [string]$cell.Text
                            if (-not [string]::IsNullOrWhiteSpace($val)) {
                                if ($CountsAsOperational) { $rowHasData.Value = $true }
                                return $val.Trim()
                            }
                        }
                    }
                    return ''
                }

                $rec = [pscustomobject]@{
                    RowNumber          = $r
                    SerialNo           = & $getColVal 'SerialNo' $false
                    Operation          = (& $getColVal 'Operation' $true).ToUpperInvariant()
                    Account            = & $getColVal 'Account' $true
                    TicketId           = & $getColVal 'TicketId' $true
                    CreatedDateTime    = & $getColVal 'CreatedDateTime' $true
                    Requester          = & $getColVal 'Requester' $true
                    RequesterEmail     = & $getColVal 'RequesterEmail' $true
                    Group              = & $getColVal 'Group' $true
                    Mode               = & $getColVal 'Mode' $true
                    Category           = & $getColVal 'Category' $true
                    Subcategory        = & $getColVal 'Subcategory' $true
                    Item               = & $getColVal 'Item' $true
                    Site               = & $getColVal 'Site' $true
                    Priority           = & $getColVal 'Priority' $true
                    Subject            = & $getColVal 'Subject' $true
                    Description        = & $getColVal 'Description' $true
                    Environment        = & $getColVal 'Environment' $true
                    Technician         = & $getColVal 'Technician' $true
                    WorklogDescription  = & $getColVal 'WorklogDescription' $true
                    WorklogTime         = & $getColVal 'WorklogTime' $true
                    WorklogAddedBy      = & $getColVal 'WorklogAddedBy' $true
                    WorklogStartEndTime = & $getColVal 'WorklogStartEndTime' $true
                    WorklogStartTime    = & $getColVal 'WorklogStartTime' $true
                    WorklogEndTime      = & $getColVal 'WorklogEndTime' $true
                    OnHoldReason        = & $getColVal 'OnHoldReason' $true
                    Status             = & $getColVal 'Status' $true
                    RootCause          = & $getColVal 'RootCause' $true
                    ResolvedBy         = & $getColVal 'ResolvedBy' $true
                    Resolution         = & $getColVal 'Resolution' $true
                    ResolvedDateTime   = & $getColVal 'ResolvedDateTime' $true
                    ClosureCode        = & $getColVal 'ClosureCode' $true
                    ClosureComments    = & $getColVal 'ClosureComments' $true
                    ClosedDateTime     = & $getColVal 'ClosedDateTime' $true
                    ApprovalFlag       = & $getColVal 'ApprovalFlag' $true
                    RowCheck           = & $getColVal 'RowCheck' $false
                }

                if ($rowHasData.Value) {
                    $records.Add($rec)
                }
            }

            return [pscustomobject]@{
                WorksheetName   = $ws.Name
                HeaderRowNumber = $headerRow
                Headers         = $headers
                Records         = $records.ToArray()
            }
        }
        finally {
            Close-ExcelPackage -ExcelPackage $pkg -NoSave
        }
    }
    finally {
        if (Test-Path -LiteralPath $snapshotPath) {
            Remove-Item -LiteralPath $snapshotPath -Force -ErrorAction SilentlyContinue
        }
    }
}

function Export-ExtractedWorkbookData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [pscustomobject]$LoadedWorkbook,

        [Parameter(Mandatory)]
        [string]$SourcePath,

        [Parameter(Mandatory)]
        [string]$OutputDirectory
    )

    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }

    $stem = [System.IO.Path]::GetFileNameWithoutExtension($SourcePath)
    $jsonPath = Join-Path $OutputDirectory "${stem}_extracted.json"
    $csvPath  = Join-Path $OutputDirectory "${stem}_extracted.csv"

    [pscustomobject]@{
        SourceWorkbook  = $SourcePath
        WorksheetName   = $LoadedWorkbook.WorksheetName
        HeaderRowNumber = $LoadedWorkbook.HeaderRowNumber
        TotalRecords    = $LoadedWorkbook.Records.Count
        Headers         = $LoadedWorkbook.Headers
        Records         = $LoadedWorkbook.Records
    } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $jsonPath -Encoding UTF8

    if ($LoadedWorkbook.Records.Count -gt 0) {
        $LoadedWorkbook.Records | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
    }

    return [pscustomobject]@{
        JsonPath = $jsonPath
        CsvPath  = $csvPath
    }
}

function Export-ExecutionReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Results,

        [Parameter(Mandatory)]
        [string]$OutputPath,

        [Parameter(Mandatory)]
        [pscustomobject]$Summary
    )

    $dir = Split-Path -Path $OutputPath -Parent
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    if (Test-Path -LiteralPath $OutputPath) {
        Remove-Item -LiteralPath $OutputPath -Force
    }

    $reportRows = @(foreach ($r in $Results) {
        $acct = if ($r.PSObject.Properties['Account']) { $r.Account } else { '' }
        [pscustomobject]@{
            'Row Number'          = $r.RowNumber
            'Operation'           = $r.Operation
            'Account'             = $acct
            'Ticket ID'           = $r.TicketId
            'Subject'             = $r.Subject
            'Execution Status'    = $r.ExecutionStatus
            'API Status Code'     = $r.ApiStatusCode
            'Result Message'      = $r.ResultMessage
            'Error Details'       = $r.ErrorDetails
            'Execution Timestamp' = $r.ExecutionTimestamp
        }
    })

    $workbookUsed = if ($Summary.PSObject.Properties['WorkbookPath']) { [string]$Summary.WorkbookPath } else { '' }
    $summaryRows = @(
        [pscustomobject]@{ Metric = 'Execution ID';       Value = $Summary.ExecutionId }
        [pscustomobject]@{ Metric = 'Execution Mode';     Value = $Summary.ExecutionMode }
        [pscustomobject]@{ Metric = 'Source Workbook';    Value = $workbookUsed }
        [pscustomobject]@{ Metric = 'Started UTC';        Value = $Summary.StartedUtc }
        [pscustomobject]@{ Metric = 'Completed UTC';      Value = $Summary.CompletedUtc }
        [pscustomobject]@{ Metric = 'Total Rows';         Value = $Summary.TotalRows }
        [pscustomobject]@{ Metric = 'SUCCESS';            Value = $Summary.SuccessCount }
        [pscustomobject]@{ Metric = 'FAILED';             Value = $Summary.FailedCount }
        [pscustomobject]@{ Metric = 'SKIPPED';            Value = $Summary.SkippedCount }
        [pscustomobject]@{ Metric = 'VALIDATION_FAILED';  Value = $Summary.ValidationFailedCount }
        [pscustomobject]@{ Metric = 'PENDING_APPROVAL';   Value = $Summary.PendingApprovalCount }
    )

    $summaryRows | Export-Excel -Path $OutputPath -WorksheetName 'Summary' -AutoSize -TableName 'ExecutionSummary' -BoldTopRow
    if ($reportRows.Count -gt 0) {
        $reportRows | Export-Excel -Path $OutputPath -WorksheetName 'ExecutionReport' -AutoSize -TableName 'TicketResults' -BoldTopRow -FreezeTopRow
    }

    return $OutputPath
}

function Save-TicketIdsToWorkbook {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ExcelPath,
        [Parameter(Mandatory)][string]$WorksheetName,
        [Parameter(Mandatory)][int]$HeaderRowNumber,
        [Parameter(Mandatory)][hashtable]$ColumnMap,
        [Parameter(Mandatory)][hashtable]$RowTicketIdMap,
        [Parameter()][hashtable]$RowStatusMap = @{}
    )

    if ($RowTicketIdMap.Count -eq 0 -and $RowStatusMap.Count -eq 0) {
        return [pscustomobject]@{ Saved = $false; UpdatedCount = 0; Message = 'No updates to write.' }
    }

    $pkg = $null
    try {
        $pkg = Open-ExcelPackage -Path $ExcelPath
        $ws  = $pkg.Workbook.Worksheets[$WorksheetName]
        if ($null -eq $ws -or $null -eq $ws.Dimension) {
            Close-ExcelPackage -ExcelPackage $pkg -NoSave
            return [pscustomobject]@{ Saved = $false; UpdatedCount = 0; Message = 'Worksheet not found.' }
        }

        $dim = $ws.Dimension
        $headerIndex = @{}
        for ($c = $dim.Start.Column; $c -le $dim.End.Column; $c++) {
            $h = ([regex]::Replace(([string]$ws.Cells[$HeaderRowNumber, $c].Text), '\s+', ' ')).Trim()
            if ($h -and -not $headerIndex.ContainsKey($h)) { $headerIndex[$h] = $c }
        }

        $ticketCol = $null
        foreach ($cand in @($ColumnMap['TicketId'])) {
            $cn = ([regex]::Replace([string]$cand, '\s+', ' ')).Trim()
            if ($cn -and $headerIndex.ContainsKey($cn)) { $ticketCol = $headerIndex[$cn]; break }
        }

        $statusCol = $null
        foreach ($cand in @($ColumnMap['Status'])) {
            $cn = ([regex]::Replace([string]$cand, '\s+', ' ')).Trim()
            if ($cn -and $headerIndex.ContainsKey($cn)) { $statusCol = $headerIndex[$cn]; break }
        }

        $updated = 0
        if ($null -ne $ticketCol) {
            foreach ($rowKey in $RowTicketIdMap.Keys) {
                $rNum = [int]$rowKey
                $tid  = ([string]$RowTicketIdMap[$rowKey]).Trim()
                if ($tid -and [string]::IsNullOrWhiteSpace([string]$ws.Cells[$rNum, $ticketCol].Text)) {
                    $ws.Cells[$rNum, $ticketCol].Value = $tid
                    $updated++
                }
            }
        }
        if ($null -ne $statusCol) {
            foreach ($rowKey in $RowStatusMap.Keys) {
                $rNum = [int]$rowKey
                $st   = ([string]$RowStatusMap[$rowKey]).Trim()
                if ($st) {
                    $ws.Cells[$rNum, $statusCol].Value = $st
                    $updated++
                }
            }
        }

        if ($updated -gt 0) {
            Close-ExcelPackage -ExcelPackage $pkg
            return [pscustomobject]@{ Saved = $true; UpdatedCount = $updated; Message = "Updated $updated cell(s) in $ExcelPath." }
        }
        else {
            Close-ExcelPackage -ExcelPackage $pkg -NoSave
            return [pscustomobject]@{ Saved = $false; UpdatedCount = 0; Message = 'No new Ticket_ID cells needed updating.' }
        }
    }
    catch {
        if ($null -ne $pkg) {
            try { Close-ExcelPackage -ExcelPackage $pkg -NoSave } catch {}
        }
        return [pscustomobject]@{
            Saved        = $false
            UpdatedCount = 0
            Message      = "Could not write Ticket_ID back to Excel (close MyTickets.xlsx if it is open in Excel): $($_.Exception.Message)"
        }
    }
}

Export-ModuleMember -Function @(
    'Resolve-TicketWorkbookPath',
    'Get-ExcelWorkbookInspection',
    'Import-TicketWorkbookRows',
    'Export-ExtractedWorkbookData',
    'Export-ExecutionReport',
    'Save-TicketIdsToWorkbook'
)

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCNEwPHs2ndgvef
# iGw6hxHuMzZGF9eE3WFjoAJiD/gv/qCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIDFCJ3o+pVGVoeOqIGa3ghs91EzIfaTDR56c20YDwV4NMA0GCSqG
# SIb3DQEBAQUABIIBACHVs07wf/VdwVLurrB942Xp8OlH49SiTo4mgGoorFS0iSFp
# dIslqd0umjDzP3fGetWslbw9sXSo3PvIClYn9nJvcrKCFZ9YAFqDMBH1YzhD469p
# 4qc5sZra6glfJMrgKtGLen79YhspKLxSzuJi0JLh9vXzEbNItEqHu2aEdtMIv70Z
# bTS5PHNgyQIbiNVfgPe5eP/u72aD+AFXHMh1l/sr6Lzs14rh2dOwave/OytjJIl0
# 6Xd9Zz+AqoCLsHF/NXcNxOmb3k+z2ucke5C0bi/OXgzvqmgVvcPZ9z/lAh4dRd8i
# 5MDn+68Xo8G+dXs8Za3nRgNvwv11HvIMtsdOMSo=
# SIG # End signature block
