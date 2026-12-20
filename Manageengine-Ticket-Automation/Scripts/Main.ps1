#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter()]
    [string]$ExcelPath = '',

    [Parameter()]
    [ValidateSet('DRY_RUN', 'CREATE_ONLY', 'UPDATE_ONLY', 'WORKLOG_ONLY', 'ON_HOLD_ONLY', 'RESOLVE_ONLY', 'CLOSE_ONLY', 'FULL_EXECUTION', 'CREATE_AND_LIFECYCLE')]
    [string]$Mode = 'DRY_RUN',

    [Parameter()]
    [string]$WorksheetName = '',

    [Parameter()]
    [switch]$ApproveDestructive,

    [Parameter()]
    [string]$ApprovalReference = '',

    [Parameter()]
    [string]$OnHoldReason = '',

    [Parameter()]
    [string]$TicketId = '',

    [Parameter()]
    [string]$SettingsPath = (Join-Path $PSScriptRoot '..\Config\Settings.psd1'),

    [Parameter()]
    [string]$LoggingConfigPath = (Join-Path $PSScriptRoot '..\Config\LoggingConfig.psd1'),

    [Parameter()]
    [switch]$EmitJsonOutput
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$moduleDir = Join-Path $PSScriptRoot '..\Modules'
Import-Module ImportExcel -ErrorAction Stop
Import-Module (Join-Path $moduleDir 'Logging.psm1') -Force
Import-Module (Join-Path $moduleDir 'Authentication.psm1') -Force
Import-Module (Join-Path $moduleDir 'ApiClient.psm1') -Force
Import-Module (Join-Path $moduleDir 'Validation.psm1') -Force
Import-Module (Join-Path $moduleDir 'ExcelProcessor.psm1') -Force
Import-Module (Join-Path $moduleDir 'TicketCreation.psm1') -Force
Import-Module (Join-Path $moduleDir 'TicketUpdate.psm1') -Force
Import-Module (Join-Path $moduleDir 'Worklog.psm1') -Force
Import-Module (Join-Path $moduleDir 'TicketOnHold.psm1') -Force
Import-Module (Join-Path $moduleDir 'Resolution.psm1') -Force
Import-Module (Join-Path $moduleDir 'TicketClosure.psm1') -Force

$settings   = Import-PowerShellDataFile -Path $SettingsPath
$logCfg     = Import-PowerShellDataFile -Path $LoggingConfigPath
$execId     = Initialize-AutomationLogger -LogDirectory $settings.Paths.LogDirectory -LoggingConfig $logCfg
$startedUtc = (Get-Date).ToUniversalTime().ToString('o')

if ($ApproveDestructive.IsPresent -and [string]::IsNullOrWhiteSpace($ApprovalReference)) {
    throw 'When -ApproveDestructive is specified, a non-empty -ApprovalReference (e.g., INC-2026-0412 or CHG-2026-0412) is required.'
}

$lockDir = Split-Path -Path $settings.Paths.LockFilePath -Parent
if ($lockDir -and -not (Test-Path -LiteralPath $lockDir)) {
    New-Item -ItemType Directory -Path $lockDir -Force | Out-Null
}

$lockStream = $null
try {
    $lockStream = [System.IO.File]::Open(
        $settings.Paths.LockFilePath,
        [System.IO.FileMode]::OpenOrCreate,
        [System.IO.FileAccess]::ReadWrite,
        [System.IO.FileShare]::None
    )
}
catch {
    Write-AutomationLog -Level 'ERROR' -Message 'Concurrent execution blocked: another automation run holds the lock.'
    throw 'Another execution is currently in progress. Wait for completion before retrying.'
}

function Resolve-EffectiveTicketIdForFollowUp {
    param(
        [Parameter(Mandatory)][pscustomobject]$Record,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null
    )

    $existingId = ([string]$Record.TicketId).Trim()
    if ($existingId -match '^\d+$') { return $existingId }

    # Auto-resolve Ticket_ID from local idempotency ledger or ManageEngine live open ticket search
    if (-not [string]::IsNullOrWhiteSpace([string]$Record.Subject)) {
        $dup = Find-ExistingDuplicateTicket -Record $Record -Settings $Settings -SecureToken $SecureToken
        if ($dup.IsDuplicate -and $dup.ExistingTicketId -match '^\d+$') {
            Write-AutomationLog -Level 'INFO' -Message "Auto-resolved existing Ticket ID $($dup.ExistingTicketId) for Row $($Record.RowNumber) via $($dup.Source)." -RowNumber $Record.RowNumber -Operation 'RESOLVE_TICKET_ID'
            return $dup.ExistingTicketId
        }
    }
    return ''
}

try {
    Write-AutomationLog -Level 'INFO' -Message "Execution started. Mode=$Mode ApprovalRef='$ApprovalReference'"
    $resolved = Resolve-TicketWorkbookPath -ExcelPath $ExcelPath -Settings $settings
    Write-AutomationLog -Level 'INFO' -Message "Loaded Excel workbook ($($resolved.SelectionSource)): $($resolved.ResolvedPath)"

    $loaded = Import-TicketWorkbookRows -ExcelPath $resolved.ResolvedPath -ColumnMap $settings.ExcelColumnMap -WorksheetName $WorksheetName
    Write-AutomationLog -Level 'INFO' -Message "Parsed worksheet '$($loaded.WorksheetName)' (Header Row: $($loaded.HeaderRowNumber), Data Rows: $($loaded.Records.Count))."

    $hdrCheck = Test-WorkbookHeaders -ActualHeaders $loaded.Headers -ColumnMap $settings.ExcelColumnMap
    if (-not $hdrCheck.IsValid) { throw "Workbook missing mandatory headers: $($hdrCheck.MissingHeaders -join ', ')" }

    $secureToken = $null
    if ($Mode -ne 'DRY_RUN') {
        $secureToken = Get-SdpApiToken -EnvironmentConfig $settings.Environment
    }

    $modeFilter = @{
        'DRY_RUN'              = @('CREATE', 'UPDATE_DESCRIPTION', 'ADD_WORKLOG', 'ON_HOLD', 'UPDATE_RESOLUTION', 'RESOLVE', 'CLOSE')
        'CREATE_ONLY'          = @('CREATE')
        'UPDATE_ONLY'          = @('UPDATE_DESCRIPTION')
        'WORKLOG_ONLY'         = @('ADD_WORKLOG')
        'ON_HOLD_ONLY'         = @('ON_HOLD')
        'RESOLVE_ONLY'         = @('UPDATE_RESOLUTION', 'RESOLVE')
        'CLOSE_ONLY'           = @('CLOSE')
        'FULL_EXECUTION'       = @('CREATE', 'UPDATE_DESCRIPTION', 'ADD_WORKLOG', 'ON_HOLD', 'UPDATE_RESOLUTION', 'RESOLVE', 'CLOSE')
        'CREATE_AND_LIFECYCLE' = @('CREATE')
    }

    $enabledOps     = $modeFilter[$Mode]
    $results        = [System.Collections.Generic.List[object]]::new()
    $rowTicketIdMap = @{}
    $rowStatusMap   = @{}

    # In ON_HOLD_ONLY mode, if the user selectively marked specific rows (Operation=ON_HOLD, OnHold_Reason filled, or Status=On Hold),
    # process those; if NONE are marked (or -OnHoldReason / -TicketId was passed), move all matching ticket rows to On Hold.
    $hasExplicitOnHoldRows = $false
    if ($Mode -eq 'ON_HOLD_ONLY' -and [string]::IsNullOrWhiteSpace($OnHoldReason) -and [string]::IsNullOrWhiteSpace($TicketId)) {
        foreach ($rCheck in $loaded.Records) {
            if ($rCheck.Operation -eq 'ON_HOLD' -or -not [string]::IsNullOrWhiteSpace([string]$rCheck.OnHoldReason) -or ([string]$rCheck.Status -match 'on[\s\-]*hold')) {
                $hasExplicitOnHoldRows = $true
                break
            }
        }
    }

    foreach ($rec in $loaded.Records) {
        $ts   = (Get-Date).ToUniversalTime().ToString('o')
        $acct = if ($rec.PSObject.Properties['Account']) { [string]$rec.Account } else { '' }

        # Optional single-ticket filter via -TicketId
        if (-not [string]::IsNullOrWhiteSpace($TicketId)) {
            $rowTid = ([string]$rec.TicketId).Trim()
            if ($rowTid -ne $TicketId.Trim()) {
                continue
            }
        }

        # Allow master-sheet rows (Operation = CREATE with all lifecycle columns filled) to work seamlessly in WORKLOG_ONLY, ON_HOLD_ONLY, RESOLVE_ONLY, CLOSE_ONLY
        $effectiveRec = $rec.PSObject.Copy()
        $effectiveOp  = $effectiveRec.Operation

        if ($effectiveOp -eq 'CREATE' -and $Mode -in @('WORKLOG_ONLY', 'ON_HOLD_ONLY', 'RESOLVE_ONLY', 'CLOSE_ONLY', 'UPDATE_ONLY')) {
            $mappedOp = switch ($Mode) {
                'WORKLOG_ONLY' {
                    $hasWlTiming = (-not [string]::IsNullOrWhiteSpace([string]$effectiveRec.WorklogTime)) -or
                                   ($effectiveRec.PSObject.Properties['WorklogStartEndTime'] -and -not [string]::IsNullOrWhiteSpace([string]$effectiveRec.WorklogStartEndTime)) -or
                                   ($effectiveRec.PSObject.Properties['WorklogStartTime'] -and -not [string]::IsNullOrWhiteSpace([string]$effectiveRec.WorklogStartTime))
                    if (-not [string]::IsNullOrWhiteSpace([string]$effectiveRec.WorklogDescription) -and $hasWlTiming) { 'ADD_WORKLOG' } else { '' }
                }
                'ON_HOLD_ONLY' {
                    if (-not $hasExplicitOnHoldRows -or -not [string]::IsNullOrWhiteSpace([string]$effectiveRec.OnHoldReason) -or ([string]$effectiveRec.Status -match 'on[\s\-]*hold')) { 'ON_HOLD' } else { '' }
                }
                'RESOLVE_ONLY' {
                    if (-not [string]::IsNullOrWhiteSpace([string]$effectiveRec.Resolution)) { 'RESOLVE' } else { '' }
                }
                'CLOSE_ONLY' {
                    if (-not [string]::IsNullOrWhiteSpace([string]$effectiveRec.ClosureCode) -or -not [string]::IsNullOrWhiteSpace([string]$effectiveRec.ClosureComments) -or -not [string]::IsNullOrWhiteSpace([string]$effectiveRec.Resolution)) { 'CLOSE' } else { '' }
                }
                'UPDATE_ONLY' {
                    if (-not [string]::IsNullOrWhiteSpace([string]$effectiveRec.Description)) { 'UPDATE_DESCRIPTION' } else { '' }
                }
            }
            if ($mappedOp) {
                $effectiveOp = $mappedOp
                $effectiveRec.Operation = $mappedOp
                if ($mappedOp -eq 'ON_HOLD' -and [string]::IsNullOrWhiteSpace([string]$effectiveRec.OnHoldReason)) {
                    $effectiveRec.OnHoldReason = if (-not [string]::IsNullOrWhiteSpace($OnHoldReason)) { $OnHoldReason.Trim() } else { 'Moved to On Hold via automation workflow.' }
                }
                if ($Mode -ne 'DRY_RUN' -and [string]::IsNullOrWhiteSpace([string]$effectiveRec.TicketId)) {
                    $resolvedTid = Resolve-EffectiveTicketIdForFollowUp -Record $effectiveRec -Settings $settings -SecureToken $secureToken
                    if ($resolvedTid) {
                        $effectiveRec.TicketId = $resolvedTid
                        $rowTicketIdMap[$rec.RowNumber] = $resolvedTid
                    }
                }
            }
        }
        elseif ($effectiveOp -eq 'ON_HOLD' -and [string]::IsNullOrWhiteSpace([string]$effectiveRec.OnHoldReason)) {
            $effectiveRec.OnHoldReason = if (-not [string]::IsNullOrWhiteSpace($OnHoldReason)) { $OnHoldReason.Trim() } else { 'Moved to On Hold via automation workflow.' }
        }

        if ($enabledOps -notcontains $effectiveOp) {
            $results.Add([pscustomobject]@{
                RowNumber = $rec.RowNumber; Operation = $rec.Operation; Account = $acct; TicketId = $rec.TicketId; Subject = $rec.Subject
                ExecutionStatus = 'SKIPPED'; ApiStatusCode = ''; ResultMessage = "Skipped by execution mode '$Mode'."
                ErrorDetails = ''; ExecutionTimestamp = $ts
            })
            continue
        }

        # Handle CREATE rows that already have a Ticket_ID recorded in Excel
        $preExistingTicketId = ''
        if ($effectiveOp -eq 'CREATE' -and -not [string]::IsNullOrWhiteSpace([string]$effectiveRec.TicketId)) {
            $preExistingTicketId = ([string]$effectiveRec.TicketId).Trim()
            if ($Mode -eq 'CREATE_ONLY' -or $Mode -eq 'DRY_RUN') {
                $results.Add([pscustomobject]@{
                    RowNumber = $rec.RowNumber; Operation = 'CREATE'; Account = $acct; TicketId = $preExistingTicketId; Subject = $rec.Subject
                    ExecutionStatus = 'SKIPPED'; ApiStatusCode = 200; ResultMessage = "Ticket already exists in Excel (Ticket ID: $preExistingTicketId)."
                    ErrorDetails = ''; ExecutionTimestamp = $ts
                })
                continue
            }
        }

        $opResult = $null
        if ($preExistingTicketId -and $Mode -eq 'CREATE_AND_LIFECYCLE') {
            $opResult = [pscustomobject]@{
                ExecutionStatus = 'SKIPPED'
                TicketId        = $preExistingTicketId
                ApiStatusCode   = 200
                ResultMessage   = "Using existing Ticket ID $preExistingTicketId from Excel for lifecycle steps."
                ErrorDetails    = ''
            }
        }
        else {
            $validation = Test-TicketOperationRow -Record $effectiveRec -Settings $settings -ApproveDestructive:$ApproveDestructive
            if ($validation.PendingApproval) {
                $results.Add([pscustomobject]@{
                    RowNumber = $rec.RowNumber; Operation = $effectiveOp; Account = $acct; TicketId = $effectiveRec.TicketId; Subject = $rec.Subject
                    ExecutionStatus = 'PENDING_APPROVAL'; ApiStatusCode = ''; ResultMessage = 'Operation requires explicit approval.'
                    ErrorDetails = ($validation.Errors -join '; '); ExecutionTimestamp = $ts
                })
                continue
            }
            if (-not $validation.IsValid) {
                $results.Add([pscustomobject]@{
                    RowNumber = $rec.RowNumber; Operation = $effectiveOp; Account = $acct; TicketId = $effectiveRec.TicketId; Subject = $rec.Subject
                    ExecutionStatus = 'VALIDATION_FAILED'; ApiStatusCode = ''; ResultMessage = 'Input validation failed.'
                    ErrorDetails = ($validation.Errors -join '; '); ExecutionTimestamp = $ts
                })
                continue
            }

            if ($Mode -eq 'DRY_RUN') {
                $results.Add([pscustomobject]@{
                    RowNumber = $rec.RowNumber; Operation = $effectiveOp; Account = $acct; TicketId = $effectiveRec.TicketId; Subject = $rec.Subject
                    ExecutionStatus = 'SKIPPED'; ApiStatusCode = ''; ResultMessage = "DRY_RUN valid: would execute $effectiveOp."
                    ErrorDetails = ''; ExecutionTimestamp = $ts
                })
                continue
            }

            $opResult = switch ($effectiveOp) {
                'CREATE'             { New-SdpTicket            -Record $effectiveRec -Settings $settings -SecureToken $secureToken }
                'UPDATE_DESCRIPTION' { Set-SdpTicketDescription -Record $effectiveRec -Settings $settings -SecureToken $secureToken }
                'ADD_WORKLOG'        { Add-SdpTicketWorklog     -Record $effectiveRec -Settings $settings -SecureToken $secureToken }
                'ON_HOLD'            { Set-SdpTicketOnHold      -Record $effectiveRec -Settings $settings -SecureToken $secureToken }
                'UPDATE_RESOLUTION'  { Set-SdpTicketResolution  -Record $effectiveRec -Settings $settings -SecureToken $secureToken }
                'RESOLVE'            { Resolve-SdpTicket        -Record $effectiveRec -Settings $settings -SecureToken $secureToken }
                'CLOSE'              { Close-SdpTicket          -Record $effectiveRec -Settings $settings -SecureToken $secureToken }
            }
        }

        if (-not [string]::IsNullOrWhiteSpace([string]$opResult.TicketId)) {
            $rowTicketIdMap[$rec.RowNumber] = [string]$opResult.TicketId
        }
        if ($opResult.ExecutionStatus -eq 'SUCCESS') {
            if ($effectiveOp -eq 'ON_HOLD') { $rowStatusMap[$rec.RowNumber] = [string]$settings.Operations.OnHoldStatusName }
            elseif ($effectiveOp -eq 'RESOLVE') { $rowStatusMap[$rec.RowNumber] = [string]$settings.Operations.ResolvedStatusName }
            elseif ($effectiveOp -eq 'CLOSE')   { $rowStatusMap[$rec.RowNumber] = [string]$settings.Operations.ClosedStatusName }
        }

        $results.Add([pscustomobject]@{
            RowNumber          = $rec.RowNumber
            Operation          = $effectiveOp
            Account            = $acct
            TicketId           = $opResult.TicketId
            Subject            = $rec.Subject
            ExecutionStatus    = $opResult.ExecutionStatus
            ApiStatusCode      = $opResult.ApiStatusCode
            ResultMessage      = $opResult.ResultMessage
            ErrorDetails       = $opResult.ErrorDetails
            ExecutionTimestamp = (Get-Date).ToUniversalTime().ToString('o')
        })

        # Single-row lifecycle chaining when Mode = CREATE_AND_LIFECYCLE (works for newly created AND existing open tickets!)
        if ($Mode -eq 'CREATE_AND_LIFECYCLE' -and $opResult.ExecutionStatus -in @('SUCCESS', 'SKIPPED') -and -not [string]::IsNullOrWhiteSpace([string]$opResult.TicketId)) {
            $chained = $rec.PSObject.Copy()
            $chained.TicketId = [string]$opResult.TicketId

            $hasResolution = -not [string]::IsNullOrWhiteSpace([string]$chained.Resolution)
            $hasClosure    = (-not [string]::IsNullOrWhiteSpace([string]$chained.ClosureCode)) -or (-not [string]::IsNullOrWhiteSpace([string]$chained.ClosureComments))
            $hasOnHold     = -not [string]::IsNullOrWhiteSpace([string]$chained.OnHoldReason)

            $chainSteps = @()
            $hasChainWlTiming = (-not [string]::IsNullOrWhiteSpace([string]$chained.WorklogTime)) -or
                                ($chained.PSObject.Properties['WorklogStartEndTime'] -and -not [string]::IsNullOrWhiteSpace([string]$chained.WorklogStartEndTime)) -or
                                ($chained.PSObject.Properties['WorklogStartTime'] -and -not [string]::IsNullOrWhiteSpace([string]$chained.WorklogStartTime))
            if (-not [string]::IsNullOrWhiteSpace([string]$chained.WorklogDescription) -and $hasChainWlTiming) {
                $chainSteps += 'ADD_WORKLOG'
            }
            if ($hasOnHold -and -not $hasResolution -and -not $hasClosure) {
                $chainSteps += 'ON_HOLD'
            }
            if ($hasResolution) {
                $chainSteps += 'RESOLVE'
            }
            if ($hasClosure) {
                $chainSteps += 'CLOSE'
            }

            foreach ($stepOp in $chainSteps) {
                $chained.Operation = $stepOp
                $stepVal = Test-TicketOperationRow -Record $chained -Settings $settings -ApproveDestructive:$ApproveDestructive
                if ($stepVal.PendingApproval -or -not $stepVal.IsValid) {
                    $results.Add([pscustomobject]@{
                        RowNumber          = $rec.RowNumber
                        Operation          = $stepOp
                        Account            = $acct
                        TicketId           = $chained.TicketId
                        Subject            = $rec.Subject
                        ExecutionStatus    = if ($stepVal.PendingApproval) { 'PENDING_APPROVAL' } else { 'VALIDATION_FAILED' }
                        ApiStatusCode      = ''
                        ResultMessage      = "Chained $stepOp blocked."
                        ErrorDetails       = ($stepVal.Errors -join '; ')
                        ExecutionTimestamp = (Get-Date).ToUniversalTime().ToString('o')
                    })
                    break
                }

                $stepRes = switch ($stepOp) {
                    'ADD_WORKLOG' { Add-SdpTicketWorklog -Record $chained -Settings $settings -SecureToken $secureToken }
                    'ON_HOLD'     { Set-SdpTicketOnHold  -Record $chained -Settings $settings -SecureToken $secureToken }
                    'RESOLVE'     { Resolve-SdpTicket    -Record $chained -Settings $settings -SecureToken $secureToken }
                    'CLOSE'       { Close-SdpTicket      -Record $chained -Settings $settings -SecureToken $secureToken }
                }

                if ($stepRes.ExecutionStatus -eq 'SUCCESS') {
                    if ($stepOp -eq 'ON_HOLD')     { $rowStatusMap[$rec.RowNumber] = [string]$settings.Operations.OnHoldStatusName }
                    elseif ($stepOp -eq 'RESOLVE') { $rowStatusMap[$rec.RowNumber] = [string]$settings.Operations.ResolvedStatusName }
                    elseif ($stepOp -eq 'CLOSE')   { $rowStatusMap[$rec.RowNumber] = [string]$settings.Operations.ClosedStatusName }
                }

                $results.Add([pscustomobject]@{
                    RowNumber          = $rec.RowNumber
                    Operation          = $stepOp
                    Account            = $acct
                    TicketId           = $stepRes.TicketId
                    Subject            = $rec.Subject
                    ExecutionStatus    = $stepRes.ExecutionStatus
                    ApiStatusCode      = $stepRes.ApiStatusCode
                    ResultMessage      = $stepRes.ResultMessage
                    ErrorDetails       = $stepRes.ErrorDetails
                    ExecutionTimestamp = (Get-Date).ToUniversalTime().ToString('o')
                })
                if ($stepRes.ExecutionStatus -notin @('SUCCESS', 'SKIPPED')) { break }
            }
        }
    }

    # Automatically write created/resolved Ticket IDs and final statuses back to MyTickets.xlsx
    $autoWriteBack = if ($settings.Operations.ContainsKey('AutoWriteBackTicketId')) { [bool]$settings.Operations.AutoWriteBackTicketId } else { $true }
    if ($Mode -ne 'DRY_RUN' -and $autoWriteBack -and ($rowTicketIdMap.Count -gt 0 -or $rowStatusMap.Count -gt 0)) {
        $wbRes = Save-TicketIdsToWorkbook `
            -ExcelPath $resolved.ResolvedPath `
            -WorksheetName $loaded.WorksheetName `
            -HeaderRowNumber $loaded.HeaderRowNumber `
            -ColumnMap $settings.ExcelColumnMap `
            -RowTicketIdMap $rowTicketIdMap `
            -RowStatusMap $rowStatusMap
        if ($wbRes.Saved) {
            Write-AutomationLog -Level 'INFO' -Message $wbRes.Message
        }
        elseif ($wbRes.Message -match 'Could not write') {
            Write-AutomationLog -Level 'WARN' -Message $wbRes.Message
        }
    }

    $completedUtc = (Get-Date).ToUniversalTime().ToString('o')
    $allResults   = $results.ToArray()
    $summary = [pscustomobject]@{
        ExecutionId           = $execId
        ExecutionMode         = $Mode
        WorkbookPath          = $resolved.ResolvedPath
        WorksheetName         = $loaded.WorksheetName
        ApprovalReference     = $ApprovalReference
        StartedUtc            = $startedUtc
        CompletedUtc          = $completedUtc
        TotalRows             = $allResults.Count
        SuccessCount          = @($allResults | Where-Object ExecutionStatus -eq 'SUCCESS').Count
        FailedCount           = @($allResults | Where-Object ExecutionStatus -eq 'FAILED').Count
        SkippedCount          = @($allResults | Where-Object ExecutionStatus -eq 'SKIPPED').Count
        ValidationFailedCount = @($allResults | Where-Object ExecutionStatus -eq 'VALIDATION_FAILED').Count
        PendingApprovalCount  = @($allResults | Where-Object ExecutionStatus -eq 'PENDING_APPROVAL').Count
    }

    $reportStamp = (Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss')
    $reportPath  = Join-Path $settings.Paths.OutputDirectory "ExecutionReport-$reportStamp-$($execId.Substring(0,8)).xlsx"
    Export-ExecutionReport -Results $allResults -OutputPath $reportPath -Summary $summary | Out-Null

    $outputObj = [pscustomobject]@{ Summary = $summary; ReportPath = $reportPath; Results = $allResults }
    if ($EmitJsonOutput) {
        $outputObj | ConvertTo-Json -Depth 6
    }
    else {
        if ($allResults.Count -gt 0) {
            $allResults | Select-Object RowNumber, Operation, Account, TicketId, ExecutionStatus, ResultMessage, ErrorDetails | Format-Table -AutoSize
        }
        $outputObj.Summary | Format-List
        Write-Output "Report saved to: $reportPath"
    }
}
finally {
    if ($null -ne $lockStream) {
        $lockStream.Close()
        $lockStream.Dispose()
    }
    if (Test-Path -LiteralPath $settings.Paths.LockFilePath) {
        Remove-Item -LiteralPath $settings.Paths.LockFilePath -Force -ErrorAction SilentlyContinue
    }
}

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAWFPa1NG7PSAPm
# hujZ3KwLxvNNVWi8Ur33pRAZvmvckKCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIJqymYJAIYZUuxb48N7nJZmRRjJ9n5LSfMWv/KruWU8yMA0GCSqG
# SIb3DQEBAQUABIIBAJZrCL3SQoLJ7jc5sV9FMzSlggeyg7fORgwkaFUumQCbzJAP
# JVPXuHEIqs1woRW6+oTDuJYMQ4etD1VKfOK/fAENM2FSDZC+Rw907IjaIZ5A6yMH
# v6KjxtFZ27NPKg/wdEjQC71hKgYRxE5IuNeSdU+o2m85jgfN0mQbM1bGKRWkXkxu
# geashtR9cc3lAd+YIOp5sv5miyRCOVMThkKKKxc0UYmVHqtzrshXi6qVj5vlGNeS
# RDgJ88pW/7GIvRhf7JBVEMkZgm99RupxipY52HOjp6+yr1ZNmD9uWTZcpryvkA9h
# jkfg/1x9I4+NO8IKUABetYPIfre8p/6znBrGdqU=
# SIG # End signature block
