#Requires -Version 7.0
Set-StrictMode -Version Latest

function Get-SafeObjectProperty {
    param(
        [AllowNull()]
        [object]$InputObject,

        [Parameter(Mandatory)]
        [string]$PropertyName
    )

    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($PropertyName)) { return $InputObject[$PropertyName] }
        return $null
    }
    $prop = $InputObject.PSObject.Properties[$PropertyName]
    if ($null -ne $prop) { return $prop.Value }
    return $null
}

function Test-SdpResponseSuccess {
    [CmdletBinding()]
    param(
        [Parameter()]
        [AllowNull()]
        [object]$Body,

        [Parameter(Mandatory)]
        [int]$HttpStatusCode
    )

    if ($HttpStatusCode -lt 200 -or $HttpStatusCode -ge 300) {
        $errorDetail = "HTTP status $HttpStatusCode indicates failure."
        $respStatus = Get-SafeObjectProperty -InputObject $Body -PropertyName 'response_status'
        if ($null -ne $respStatus) {
            $msgs = @()
            foreach ($st in @($respStatus)) {
                $stMessages = Get-SafeObjectProperty -InputObject $st -PropertyName 'messages'
                foreach ($m in @($stMessages)) {
                    if ($null -eq $m) { continue }
                    $mCode  = [string](Get-SafeObjectProperty -InputObject $m -PropertyName 'status_code')
                    $mText  = [string](Get-SafeObjectProperty -InputObject $m -PropertyName 'message')
                    $mField = [string](Get-SafeObjectProperty -InputObject $m -PropertyName 'field')
                    if ($mText) {
                        $suffix = if ($mField) { " (field: $mField)" } else { '' }
                        $msgs += "${mCode}: ${mText}${suffix}"
                    }
                }
            }
            if ($msgs.Count -gt 0) {
                $errorDetail = "HTTP $HttpStatusCode - $($msgs -join '; ')"
            }
        }
        return [pscustomobject]@{
            IsSuccess     = $false
            SdpStatusCode = $null
            Message       = $errorDetail
        }
    }

    if ($null -eq $Body) {
        return [pscustomobject]@{
            IsSuccess     = $false
            SdpStatusCode = $null
            Message       = 'API returned an empty response body.'
        }
    }

    $respStatus = Get-SafeObjectProperty -InputObject $Body -PropertyName 'response_status'
    if ($null -ne $respStatus) {
        $statuses = @($respStatus)
        $finalCode = 2000
        $warnings = @()
        foreach ($st in $statuses) {
            if ($null -eq $st) { continue }
            $rawCode = Get-SafeObjectProperty -InputObject $st -PropertyName 'status_code'
            $code = 0
            if ($null -ne $rawCode) { [void][int]::TryParse([string]$rawCode, [ref]$code) }
            $statusWord = [string](Get-SafeObjectProperty -InputObject $st -PropertyName 'status')

            # ManageEngine SDP v3: 2000 = success, 2001 = success with partial warnings
            $failedByCode = ($code -notin @(2000, 2001))
            $failedByWord = (-not [string]::IsNullOrWhiteSpace($statusWord) -and $statusWord -ine 'success')

            $msgs = @()
            $stMessages = Get-SafeObjectProperty -InputObject $st -PropertyName 'messages'
            foreach ($m in @($stMessages)) {
                if ($null -eq $m) { continue }
                $mCode  = [string](Get-SafeObjectProperty -InputObject $m -PropertyName 'status_code')
                $mText  = [string](Get-SafeObjectProperty -InputObject $m -PropertyName 'message')
                $mField = [string](Get-SafeObjectProperty -InputObject $m -PropertyName 'field')
                $suffix = if ($mField) { " (field: $mField)" } else { '' }
                if ($mText) { $msgs += "${mCode}: ${mText}${suffix}" }
            }

            if ($failedByCode -or $failedByWord) {
                return [pscustomobject]@{
                    IsSuccess     = $false
                    SdpStatusCode = $code
                    Message       = if ($msgs.Count -gt 0) { $msgs -join '; ' } else { "SDP API failed with status_code=$code status=$statusWord" }
                }
            }

            if ($code -eq 2001) {
                $finalCode = 2001
                $warnings += $msgs
            }
        }
        return [pscustomobject]@{
            IsSuccess     = $true
            SdpStatusCode = $finalCode
            Message       = if ($warnings.Count -gt 0) { "Success (with warnings: $($warnings -join '; '))" } else { 'Success' }
        }
    }

    return [pscustomobject]@{
        IsSuccess     = $true
        SdpStatusCode = 2000
        Message       = 'HTTP 2xx without response_status wrapper.'
    }
}

function Invoke-SdpApiRequest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [hashtable]$Settings,

        [Parameter(Mandatory)]
        [ValidateSet('GET', 'POST', 'PUT', 'DELETE')]
        [string]$Method,

        [Parameter(Mandatory)]
        [string]$EndpointPath,

        [Parameter()]
        [System.Collections.IDictionary]$InputData = $null,

        [Parameter()]
        [System.Security.SecureString]$SecureToken = $null,

        [Parameter()]
        [switch]$Idempotent,

        [Parameter()]
        [Nullable[int]]$RowNumber = $null,

        [Parameter()]
        [string]$Operation = '',

        [Parameter()]
        [string]$TicketId = ''
    )

    $baseUrl = $Settings.Environment.InstanceUrl.TrimEnd('/')
    $uri = "$baseUrl$EndpointPath"
    $headers = Get-SdpAuthHeaders -EnvironmentConfig $Settings.Environment -SecureToken $SecureToken

    $timeoutSec = [int]$Settings.Http.TimeoutSeconds
    $maxRetries = [int]$Settings.Http.MaxRetries
    $baseDelay  = [int]$Settings.Http.InitialRetryDelaySec
    $retryCodes = @($Settings.Http.RetryableStatusCodes)

    $canRetry = ($Method -eq 'GET') -or $Idempotent.IsPresent -or [bool]$Settings.Http.RetryNonIdempotent
    $attemptsAllowed = if ($canRetry) { $maxRetries + 1 } else { 1 }

    $requestParams = @{
        Method             = $Method
        Headers            = $headers
        TimeoutSec         = $timeoutSec
        SkipHttpErrorCheck = $true
    }

    if ($Settings.Environment.AllowUntrustedSsl) {
        $requestParams.SkipCertificateCheck = $true
    }

    if ($null -ne $InputData) {
        $jsonPayload = $InputData | ConvertTo-Json -Depth 10 -Compress
        if ($Method -eq 'GET') {
            $encoded = [System.Uri]::EscapeDataString($jsonPayload)
            $separator = if ($uri.Contains('?')) { '&' } else { '?' }
            $uri = "$uri${separator}input_data=$encoded"
        }
        else {
            $requestParams.ContentType = 'application/x-www-form-urlencoded; charset=utf-8'
            $requestParams.Body = "input_data=$([System.Uri]::EscapeDataString($jsonPayload))"
        }
    }

    $requestParams.Uri = $uri

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $attempt = 0

    while ($attempt -lt $attemptsAllowed) {
        $attempt++
        try {
            $response   = Invoke-WebRequest @requestParams
            $statusCode = [int]$response.StatusCode
            if ($response.Content -is [byte[]]) {
                $rawContent = [System.Text.Encoding]::UTF8.GetString($response.Content)
            }
            else {
                $rawContent = [string]$response.Content
            }

            $parsedBody = $null
            if (-not [string]::IsNullOrWhiteSpace($rawContent)) {
                try { $parsedBody = $rawContent | ConvertFrom-Json -Depth 15 } catch { $parsedBody = $null }
            }

            if (($retryCodes -contains $statusCode) -and ($attempt -lt $attemptsAllowed)) {
                $retryAfter = 0
                if ($response.Headers) {
                    foreach ($hKey in $response.Headers.Keys) {
                        if ([string]$hKey -ieq 'Retry-After') {
                            [void][int]::TryParse(([string]($response.Headers[$hKey] | Select-Object -First 1)), [ref]$retryAfter)
                            break
                        }
                    }
                }
                $delay = if ($retryAfter -gt 0) { $retryAfter } else { [int]($baseDelay * [math]::Pow(2, ($attempt - 1))) }
                Write-AutomationLog -Level 'WARN' -Message "Transient HTTP $statusCode on $Method $EndpointPath. Retrying in ${delay}s (attempt $attempt/$attemptsAllowed)." `
                    -RowNumber $RowNumber -Operation $Operation -TicketId $TicketId -ApiEndpoint $EndpointPath -HttpMethod $Method -HttpStatusCode $statusCode
                if ($delay -gt 0) { Start-Sleep -Seconds $delay }
                continue
            }

            $sw.Stop()
            $validation = Test-SdpResponseSuccess -Body $parsedBody -HttpStatusCode $statusCode

            $result = [pscustomobject]@{
                Success        = $validation.IsSuccess
                HttpStatusCode = $statusCode
                SdpStatusCode  = $validation.SdpStatusCode
                Message        = $validation.Message
                Body           = $parsedBody
                RawContent     = $rawContent
                Endpoint       = $EndpointPath
                Method         = $Method
                DurationMs     = $sw.ElapsedMilliseconds
            }

            $logLevel = if ($result.Success) { 'INFO' } else { 'ERROR' }
            Write-AutomationLog -Level $logLevel -Message "API $Method $EndpointPath completed (HTTP $statusCode)." `
                -RowNumber $RowNumber -Operation $Operation -TicketId $TicketId -ApiEndpoint $EndpointPath -HttpMethod $Method `
                -HttpStatusCode $statusCode -ExecutionResult $(if ($result.Success) { 'SUCCESS' } else { 'FAILED' }) `
                -ErrorMessage $(if ($result.Success) { '' } else { $result.Message }) -DurationMs $sw.ElapsedMilliseconds

            return $result
        }
        catch {
            $errMsg = $_.Exception.Message
            $isTransientNetwork = ($errMsg -match 'timed out|timeout|connection|temporarily unavailable|reset')
            if ($isTransientNetwork -and ($attempt -lt $attemptsAllowed)) {
                $delay = [int]($baseDelay * [math]::Pow(2, ($attempt - 1)))
                Write-AutomationLog -Level 'WARN' -Message "Network/timeout error on $Method $EndpointPath. Retrying in ${delay}s (attempt $attempt/$attemptsAllowed)." `
                    -RowNumber $RowNumber -Operation $Operation -TicketId $TicketId -ApiEndpoint $EndpointPath -HttpMethod $Method -ErrorMessage $errMsg
                if ($delay -gt 0) { Start-Sleep -Seconds $delay }
                continue
            }

            $sw.Stop()
            Write-AutomationLog -Level 'ERROR' -Message "API transport failure on $Method $EndpointPath." `
                -RowNumber $RowNumber -Operation $Operation -TicketId $TicketId -ApiEndpoint $EndpointPath -HttpMethod $Method `
                -HttpStatusCode 0 -ExecutionResult 'FAILED' -ErrorMessage $errMsg -DurationMs $sw.ElapsedMilliseconds

            return [pscustomobject]@{
                Success        = $false
                HttpStatusCode = 0
                SdpStatusCode  = $null
                Message        = $errMsg
                Body           = $null
                RawContent     = ''
                Endpoint       = $EndpointPath
                Method         = $Method
                DurationMs     = $sw.ElapsedMilliseconds
            }
        }
    }
}

function Invoke-SdpEnvironmentDiscovery {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [hashtable]$Settings,

        [Parameter()]
        [System.Security.SecureString]$SecureToken = $null
    )

    $v3ListProbe = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' -EndpointPath $Settings.Endpoints.Requests `
        -InputData @{ list_info = @{ row_count = 1; start_index = 1 } } -SecureToken $SecureToken -Idempotent -Operation 'DISCOVERY'

    $sampleTicketId = $null
    $sampleFields   = @()
    $requestsList = Get-SafeObjectProperty -InputObject $v3ListProbe.Body -PropertyName 'requests'
    if ($v3ListProbe.Success -and $null -ne $requestsList) {
        $firstReq = @($requestsList) | Select-Object -First 1
        if ($null -ne $firstReq) {
            $idVal = Get-SafeObjectProperty -InputObject $firstReq -PropertyName 'id'
            if ($null -ne $idVal) { $sampleTicketId = [string]$idVal }
            $sampleFields = @($firstReq.PSObject.Properties.Name)
        }
    }

    $resolutionEndpointSupported = 'UNVERIFIED'
    $worklogEndpointSupported    = 'UNVERIFIED'

    if ($sampleTicketId) {
        $wlProbe = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' `
            -EndpointPath ($Settings.Endpoints.Worklogs -f $sampleTicketId) -SecureToken $SecureToken -Idempotent -Operation 'DISCOVERY'
        $worklogEndpointSupported = if ($wlProbe.HttpStatusCode -in @(200, 204)) { 'SUPPORTED' } else { "HTTP_$($wlProbe.HttpStatusCode)" }

        $resProbe = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' `
            -EndpointPath ($Settings.Endpoints.Resolutions -f $sampleTicketId) -SecureToken $SecureToken -Idempotent -Operation 'DISCOVERY'
        $resolutionEndpointSupported = if ($resProbe.HttpStatusCode -in @(200, 204)) { 'SUPPORTED' } else { "HTTP_$($resProbe.HttpStatusCode)" }
    }

    return [pscustomobject]@{
        InstanceUrl              = $Settings.Environment.InstanceUrl
        ApiV3Reachable           = $v3ListProbe.Success
        ApiV3HttpStatus          = $v3ListProbe.HttpStatusCode
        ApiV3SdpStatus           = $v3ListProbe.SdpStatusCode
        SampleTicketId           = $sampleTicketId
        DiscoveredRequestFields  = $sampleFields
        WorklogEndpointStatus    = $worklogEndpointSupported
        ResolutionEndpointStatus = $resolutionEndpointSupported
        PaginationSupported      = ($null -ne (Get-SafeObjectProperty -InputObject $v3ListProbe.Body -PropertyName 'list_info'))
        DiagnosticMessage        = $v3ListProbe.Message
    }
}

Export-ModuleMember -Function @(
    'Test-SdpResponseSuccess',
    'Invoke-SdpApiRequest',
    'Invoke-SdpEnvironmentDiscovery'
)

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA2vFpV4LvIkhmw
# QBKEDrgkys1mvwU08QaItsaXbLGycaCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIF6khmTI2XSWwfdWISu/6xEn7fwJdU+zn3uIe0F9nfIAMA0GCSqG
# SIb3DQEBAQUABIIBACsShZZZwfIYFFZ2nSIRfs7jScGjE2ZwJEGEwC9GIsF6yBNU
# ZBVRiYdjmcg1H/q59naj/GPmcpxzqrpXJPdce+AvV/dmq2SXTACaFfbdXIkG1GYZ
# uCwQgmveXPdsMJvdQN8H9d5ADXR3imtE+iUKtM5PsmLTWZXxQ+cVnljM6vvgw3xm
# vEgwkJ9sRWTUkAwQoNbKDhoZSA2QUMWgxlai7fYvFefcvOKE4Hve0kbL6WezgDN5
# dSHhX3oK1lLBoYrTjS9kF1tt+QIS8uF4Q5U1HMNJ4/6LOA5vwzf72Qq6RcfRc64Q
# 7L96HiSmFHWqc7c+30jQtUzsRzlRXShG/Sht2JU=
# SIG # End signature block
