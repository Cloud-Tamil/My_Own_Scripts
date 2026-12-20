#Requires -Version 7.0
Set-StrictMode -Version Latest

$script:LogContext = @{
    ExecutionId     = [guid]::NewGuid().ToString()
    LogDirectory    = $null
    LogFilePath     = $null
    MinimumLevel    = 'INFO'
    WriteConsole    = $true
    WriteJsonl      = $true
    RetentionDays   = 30
    RedactFields    = @('authtoken', 'Authorization', 'SDP_API_TOKEN', 'SDP_IIS_TRIGGER_KEY', 'Password', 'Secret')
    CachedSecrets   = @()
}

$script:LevelPriority = @{
    DEBUG = 10
    INFO  = 20
    WARN  = 30
    ERROR = 40
}

function Update-CachedLogSecrets {
    $secrets = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    foreach ($envSecretName in @('SDP_API_TOKEN', 'SDP_IIS_TRIGGER_KEY')) {
        foreach ($scope in @('Process', 'User', 'Machine')) {
            try {
                $val = [Environment]::GetEnvironmentVariable($envSecretName, $scope)
                if (-not [string]::IsNullOrWhiteSpace($val) -and $val.Trim().Length -ge 8) {
                    [void]$secrets.Add($val.Trim())
                }
            }
            catch {
                # Ignore inaccessible environment scopes
            }
        }
    }
    $script:LogContext.CachedSecrets = @($secrets)
}

function Initialize-AutomationLogger {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$LogDirectory,

        [Parameter()]
        [hashtable]$LoggingConfig = @{},

        [Parameter()]
        [string]$ExecutionId = ([guid]::NewGuid().ToString())
    )

    if (-not (Test-Path -LiteralPath $LogDirectory)) {
        New-Item -ItemType Directory -Path $LogDirectory -Force | Out-Null
    }

    $dateStamp = (Get-Date).ToUniversalTime().ToString('yyyyMMdd')
    $script:LogContext.ExecutionId  = $ExecutionId
    $script:LogContext.LogDirectory = $LogDirectory
    $script:LogContext.LogFilePath  = Join-Path $LogDirectory "sdp-automation-$dateStamp.jsonl"

    if ($LoggingConfig.ContainsKey('MinimumLevel') -and $script:LevelPriority.ContainsKey([string]$LoggingConfig.MinimumLevel)) {
        $script:LogContext.MinimumLevel = [string]$LoggingConfig.MinimumLevel
    }
    if ($LoggingConfig.ContainsKey('WriteToConsole'))   { $script:LogContext.WriteConsole  = [bool]$LoggingConfig.WriteToConsole }
    if ($LoggingConfig.ContainsKey('WriteToJsonLines')) { $script:LogContext.WriteJsonl    = [bool]$LoggingConfig.WriteToJsonLines }
    if ($LoggingConfig.ContainsKey('RedactFields'))     { $script:LogContext.RedactFields  = @($LoggingConfig.RedactFields) }
    if ($LoggingConfig.ContainsKey('RetentionDays'))    { $script:LogContext.RetentionDays = [int]$LoggingConfig.RetentionDays }

    Update-CachedLogSecrets

    if ($script:LogContext.RetentionDays -gt 0) {
        try {
            $cutoff = (Get-Date).AddDays(-1 * $script:LogContext.RetentionDays)
            Get-ChildItem -LiteralPath $LogDirectory -Filter 'sdp-automation-*.jsonl' -File -ErrorAction SilentlyContinue |
                Where-Object { $_.LastWriteTime -lt $cutoff } |
                Remove-Item -Force -ErrorAction SilentlyContinue
        }
        catch {
            # Do not block execution if old log cleanup fails
        }
    }

    return $script:LogContext.ExecutionId
}

function Protect-LogText {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )

    if ([string]::IsNullOrEmpty($Text)) { return $Text }

    $sanitized = $Text
    foreach ($field in $script:LogContext.RedactFields) {
        if ([string]::IsNullOrWhiteSpace([string]$field)) { continue }
        $escaped = [regex]::Escape([string]$field)
        $sanitized = [regex]::Replace(
            $sanitized,
            "(?i)($escaped\s*[:=]\s*[`"']?)([^`"'\s,&}]+)",
            '$1[REDACTED]'
        )
    }

    foreach ($secret in $script:LogContext.CachedSecrets) {
        if (-not [string]::IsNullOrEmpty($secret)) {
            $sanitized = $sanitized.Replace($secret, '[REDACTED_SECRET]')
        }
    }

    return $sanitized
}

function Write-AutomationLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('DEBUG', 'INFO', 'WARN', 'ERROR')]
        [string]$Level,

        [Parameter(Mandatory)]
        [string]$Message,

        [Parameter()]
        [Nullable[int]]$RowNumber = $null,

        [Parameter()]
        [string]$Operation = '',

        [Parameter()]
        [string]$TicketId = '',

        [Parameter()]
        [string]$ApiEndpoint = '',

        [Parameter()]
        [string]$HttpMethod = '',

        [Parameter()]
        [Nullable[int]]$HttpStatusCode = $null,

        [Parameter()]
        [string]$ExecutionResult = '',

        [Parameter()]
        [string]$ErrorMessage = '',

        [Parameter()]
        [Nullable[long]]$DurationMs = $null
    )

    if ($script:LevelPriority[$Level] -lt $script:LevelPriority[$script:LogContext.MinimumLevel]) {
        return
    }

    $entry = [ordered]@{
        execution_id     = $script:LogContext.ExecutionId
        timestamp_utc    = (Get-Date).ToUniversalTime().ToString('o')
        level            = $Level
        row_number       = $RowNumber
        operation        = $Operation
        ticket_id        = $TicketId
        api_endpoint     = Protect-LogText -Text $ApiEndpoint
        http_method      = $HttpMethod
        http_status_code = $HttpStatusCode
        execution_result = $ExecutionResult
        message          = Protect-LogText -Text $Message
        error_message    = Protect-LogText -Text $ErrorMessage
        duration_ms      = $DurationMs
    }

    $jsonLine = $entry | ConvertTo-Json -Compress -Depth 5

    if ($script:LogContext.WriteJsonl -and -not [string]::IsNullOrWhiteSpace($script:LogContext.LogFilePath)) {
        Add-Content -LiteralPath $script:LogContext.LogFilePath -Value $jsonLine -Encoding UTF8
    }

    if ($script:LogContext.WriteConsole) {
        $execShort = $entry.execution_id.Substring(0, [math]::Min(8, $entry.execution_id.Length))
        $line = "[$($entry.timestamp_utc)] [$Level] [Exec:$execShort] $($entry.message)"
        if ($ErrorMessage) { $line += " | Error: $($entry.error_message)" }
        switch ($Level) {
            'ERROR' { Write-Host $line -ForegroundColor Red }
            'WARN'  { Write-Host $line -ForegroundColor Yellow }
            'DEBUG' { Write-Host $line -ForegroundColor DarkGray }
            default { Write-Host $line -ForegroundColor Gray }
        }
    }
}

function Get-CurrentExecutionId {
    return $script:LogContext.ExecutionId
}

Export-ModuleMember -Function @(
    'Initialize-AutomationLogger',
    'Write-AutomationLog',
    'Protect-LogText',
    'Get-CurrentExecutionId'
)

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBaWfPvAZTCDWyS
# 8zXhG9xZ9reVeXsGQ0+um5stnhz8MqCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIO8B5L74xogsYttu6yxbJPKV32Ooy5YRUJPCR0NPbCTKMA0GCSqG
# SIb3DQEBAQUABIIBAJtUYyEF1MEx1PE8idTQjFDuZX1FzKw8cmVOKelmOTQA2X/X
# 45N/Gt0XLxVk6nXJUYqqqThjT0cX2qvLcq6HJW3iovG72hOuWIbtThmOhPPAdUfr
# G0knTK6b2kpJJxmYh2o7zzjtiU/lMXF8WOxRiKr1EXaS6ec2g8ZhYd46g5sapD0q
# Y2C0jHuYfYWtd7GBdcWvQSVgQBWTCmd8vRME6Pxs3ivyJKbzwG2+rJOajKUFAu26
# c0mudzk1UKETE+q3LSUU+YWkuFI/Oxfpx5u/GvHZvzpCQkGReVO+Exwq7NC8DTOy
# 0jVFv7fvemKkhm9tBcp26ZtaQRBLbW2In4uU+SQ=
# SIG # End signature block
