#Requires -Version 7.0
Set-StrictMode -Version Latest

$script:TechnicianLookupCache = @{}
$script:AccountDirectoryCache = $null
$script:AccountLookupCache    = @{}

function Get-SafePropString {
    param(
        [AllowNull()][object]$Obj,
        [Parameter(Mandatory)][string]$Name
    )
    if ($null -eq $Obj) { return '' }
    if ($Obj -is [System.Collections.IDictionary]) {
        if ($Obj.Contains($Name) -and $null -ne $Obj[$Name]) { return ([string]$Obj[$Name]).Trim() }
        return ''
    }
    $prop = $Obj.PSObject.Properties[$Name]
    if ($null -ne $prop -and $null -ne $prop.Value) { return ([string]$prop.Value).Trim() }
    return ''
}

function Test-TechnicianMatch {
    param(
        [Parameter(Mandatory)][object]$Candidate,
        [Parameter(Mandatory)][string]$Identifier,
        [string]$FallbackEmail = ''
    )

    $target = $Identifier.Trim().ToLowerInvariant()
    $emailTarget = $FallbackEmail.Trim().ToLowerInvariant()

    foreach ($field in @('id', 'name', 'email_id', 'employee_id', 'login_name', 'first_name', 'last_name')) {
        $val = (Get-SafePropString -Obj $Candidate -Name $field).ToLowerInvariant()
        if (-not [string]::IsNullOrWhiteSpace($val)) {
            if ($val -eq $target) { return $true }
            if ($emailTarget -and $field -eq 'email_id' -and $val -eq $emailTarget) { return $true }
        }
    }
    return $false
}

function Resolve-SdpTechnician {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$TechnicianValue,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null,
        [Parameter()][string]$RequesterValue = '',
        [Parameter()][string]$RequesterEmail = '',
        [Parameter()][Nullable[int]]$RowNumber = $null
    )

    $trimmed = $TechnicianValue.Trim()
    if ([string]::IsNullOrWhiteSpace($trimmed)) { return $null }

    $fallbackEmail = ''
    if ($trimmed -match '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
        $fallbackEmail = $trimmed
    }
    elseif (-not [string]::IsNullOrWhiteSpace($RequesterEmail) -and $trimmed -ieq $RequesterValue.Trim()) {
        $fallbackEmail = $RequesterEmail.Trim()
    }

    $cacheKey = "$($trimmed.ToLowerInvariant())|$($fallbackEmail.ToLowerInvariant())"
    if ($script:TechnicianLookupCache.ContainsKey($cacheKey)) {
        return $script:TechnicianLookupCache[$cacheKey]
    }

    $shouldLookup = $true
    if ($Settings.Operations.ContainsKey('ResolveTechnicianFromSdp')) {
        $shouldLookup = [bool]$Settings.Operations.ResolveTechnicianFromSdp
    }

    $matched = $null

    if ($shouldLookup) {
        $techEndpoint = if ($Settings.Endpoints.ContainsKey('Technicians') -and $Settings.Endpoints.Technicians) {
            [string]$Settings.Endpoints.Technicians
        } else { '/api/v3/technicians' }

        $usersEndpoint = if ($Settings.Endpoints.ContainsKey('Users') -and $Settings.Endpoints.Users) {
            [string]$Settings.Endpoints.Users
        } else { '/api/v3/users' }

        # 1. Check /api/v3/users FIRST (works even when technician-admin endpoint /api/v3/technicians returns HTTP 403)
        $userCriteria = if ($fallbackEmail) {
            @{ field = 'email_id'; condition = 'is'; value = $fallbackEmail }
        } else {
            @{ field = 'name'; condition = 'contains'; value = $trimmed }
        }
        $uResp = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' -EndpointPath $usersEndpoint `
            -InputData @{ list_info = @{ row_count = 20; start_index = 1; search_criteria = $userCriteria } } `
            -SecureToken $SecureToken -Idempotent -RowNumber $RowNumber -Operation 'LOOKUP_USER_TECH'

        if ($uResp.Success -and $null -ne $uResp.Body -and $uResp.Body.PSObject.Properties['users']) {
            foreach ($u in @($uResp.Body.users)) {
                if ($null -ne $u -and (Test-TechnicianMatch -Candidate $u -Identifier $trimmed -FallbackEmail $fallbackEmail)) {
                    $matched = $u
                    break
                }
            }
        }

        # 2. Targeted search on /api/v3/technicians if /api/v3/users did not match
        $techEndpointBlocked = $false
        if ($null -eq $matched) {
            $searchAttempts = [System.Collections.Generic.List[hashtable]]::new()
            if ($fallbackEmail) {
                $searchAttempts.Add(@{ field = 'email_id'; condition = 'is'; value = $fallbackEmail })
            }
            $searchAttempts.Add(@{ field = 'employee_id'; condition = 'is'; value = $trimmed })
            $searchAttempts.Add(@{ field = 'login_name';  condition = 'is'; value = $trimmed })
            $searchAttempts.Add(@{ field = 'name';        condition = 'is'; value = $trimmed })

            foreach ($criteria in $searchAttempts) {
                $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' -EndpointPath $techEndpoint `
                    -InputData @{ list_info = @{ row_count = 10; start_index = 1; search_criteria = $criteria } } `
                    -SecureToken $SecureToken -Idempotent -RowNumber $RowNumber -Operation 'LOOKUP_TECHNICIAN'

                if ($resp.HttpStatusCode -in @(401, 403, 404)) {
                    $techEndpointBlocked = $true
                    break
                }
                if ($resp.Success -and $null -ne $resp.Body -and $resp.Body.PSObject.Properties['technicians']) {
                    foreach ($t in @($resp.Body.technicians)) {
                        if ($null -ne $t -and (Test-TechnicianMatch -Candidate $t -Identifier $trimmed -FallbackEmail $fallbackEmail)) {
                            $matched = $t
                            break
                        }
                    }
                }
                if ($null -ne $matched) { break }
            }
        }

        # 3. If search_criteria wasn't matched on /api/v3/technicians, scan first 100 technicians
        if ($null -eq $matched -and -not $techEndpointBlocked) {
            $listResp = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' -EndpointPath $techEndpoint `
                -InputData @{ list_info = @{ row_count = 100; start_index = 1 } } `
                -SecureToken $SecureToken -Idempotent -RowNumber $RowNumber -Operation 'LOOKUP_TECHNICIAN_LIST'

            if ($listResp.Success -and $null -ne $listResp.Body -and $listResp.Body.PSObject.Properties['technicians']) {
                foreach ($t in @($listResp.Body.technicians)) {
                    if ($null -ne $t -and (Test-TechnicianMatch -Candidate $t -Identifier $trimmed -FallbackEmail $fallbackEmail)) {
                        $matched = $t
                        break
                    }
                }
            }
        }

        # 4. Fallback: inspect recent requests via GET /api/v3/requests for matching technician object
        if ($null -eq $matched) {
            $reqScan = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' -EndpointPath $Settings.Endpoints.Requests `
                -InputData @{ list_info = @{ row_count = 50; start_index = 1 } } `
                -SecureToken $SecureToken -Idempotent -RowNumber $RowNumber -Operation 'LOOKUP_TECH_FROM_REQUESTS'

            if ($reqScan.Success -and $null -ne $reqScan.Body -and $reqScan.Body.PSObject.Properties['requests']) {
                foreach ($rq in @($reqScan.Body.requests)) {
                    if ($null -eq $rq) { continue }
                    $tProp = $rq.PSObject.Properties['technician']
                    $tObj  = if ($null -ne $tProp) { $tProp.Value } else { $null }
                    if ($null -ne $tObj -and (Test-TechnicianMatch -Candidate $tObj -Identifier $trimmed -FallbackEmail $fallbackEmail)) {
                        $matched = $tObj
                        break
                    }
                }
            }
        }
    }

    $candidates = [System.Collections.Generic.List[hashtable]]::new()

    if ($null -ne $matched) {
        $mId    = Get-SafePropString -Obj $matched -Name 'id'
        $mName  = Get-SafePropString -Obj $matched -Name 'name'
        $mEmail = Get-SafePropString -Obj $matched -Name 'email_id'

        if ($mId)    { $candidates.Add(@{ id = $mId }) }
        if ($mName)  { $candidates.Add(@{ name = $mName }) }
        if ($mEmail) { $candidates.Add(@{ email_id = $mEmail }) }
        Write-AutomationLog -Level 'INFO' -Message "Resolved Technician '$trimmed' -> id='$mId' name='$mName'" -RowNumber $RowNumber -Operation 'LOOKUP_TECHNICIAN'
    }
    else {
        # No API lookup match: prefer email_id when Technician is an email or matches Requester with RequesterEmail
        if ($fallbackEmail) {
            $candidates.Add(@{ email_id = $fallbackEmail })
        }
        if ($trimmed -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
            $candidates.Add(@{ name = $trimmed })
        }
    }

    $result = [pscustomobject]@{
        Primary    = if ($candidates.Count -gt 0) { $candidates[0] } else { @{ name = $trimmed } }
        Candidates = $candidates.ToArray()
    }
    $script:TechnicianLookupCache[$cacheKey] = $result
    return $result
}

function Get-CompactAlphaNumKey {
    param([AllowNull()][string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return '' }
    $normalized = ($Value.Trim() -replace '\band\b', '&')
    return ([regex]::Replace($normalized.ToLowerInvariant(), '[^a-z0-9]+', ''))
}

function Get-SdpAccountDirectory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null,
        [Parameter()][Nullable[int]]$RowNumber = $null
    )

    if ($null -ne $script:AccountDirectoryCache) {
        return $script:AccountDirectoryCache
    }

    $seen = @{}
    $accounts = [System.Collections.Generic.List[hashtable]]::new()

    $addAccount = {
        param($Obj)
        if ($null -eq $Obj) { return }
        $aId   = Get-SafePropString -Obj $Obj -Name 'id'
        $aName = Get-SafePropString -Obj $Obj -Name 'name'
        if (-not $aId -and -not $aName) { return }
        $k = if ($aId) { "id:$aId" } else { "name:$($aName.ToLowerInvariant())" }
        if (-not $seen.ContainsKey($k)) {
            $seen[$k] = $true
            $accounts.Add(@{ id = $aId; name = $aName })
        }
    }

    $acctEndpoint = if ($Settings.Endpoints.ContainsKey('Accounts') -and $Settings.Endpoints.Accounts) {
        [string]$Settings.Endpoints.Accounts
    } else { '/api/v3/accounts' }

    # 1. Try /api/v3/accounts (SDP MSP accounts endpoint)
    $acctResp = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' -EndpointPath $acctEndpoint `
        -InputData @{ list_info = @{ row_count = 100; start_index = 1 } } `
        -SecureToken $SecureToken -Idempotent -RowNumber $RowNumber -Operation 'LOOKUP_ACCOUNTS'

    if ($acctResp.Success -and $null -ne $acctResp.Body -and $acctResp.Body.PSObject.Properties['accounts']) {
        foreach ($a in @($acctResp.Body.accounts)) { & $addAccount $a }
    }

    # 2. Also harvest accounts seen on recent requests (works even if /api/v3/accounts is 403/404)
    if ($accounts.Count -eq 0) {
        $reqScan = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' -EndpointPath $Settings.Endpoints.Requests `
            -InputData @{ list_info = @{ row_count = 100; start_index = 1 } } `
            -SecureToken $SecureToken -Idempotent -RowNumber $RowNumber -Operation 'LOOKUP_ACCOUNTS_FROM_REQUESTS'

        if ($reqScan.Success -and $null -ne $reqScan.Body -and $reqScan.Body.PSObject.Properties['requests']) {
            foreach ($rq in @($reqScan.Body.requests)) {
                if ($null -eq $rq) { continue }
                $aProp = $rq.PSObject.Properties['account']
                if ($null -ne $aProp -and $null -ne $aProp.Value) {
                    & $addAccount $aProp.Value
                }
            }
        }
    }

    $script:AccountDirectoryCache = $accounts.ToArray()
    return $script:AccountDirectoryCache
}

function Resolve-SdpAccount {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$AccountValue,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null,
        [Parameter()][Nullable[int]]$RowNumber = $null
    )

    $trimmed = ($AccountValue.Trim() -replace '\s+', ' ')
    $cacheKey = $trimmed.ToLowerInvariant()
    if ($script:AccountLookupCache.ContainsKey($cacheKey)) {
        return $script:AccountLookupCache[$cacheKey]
    }

    $directory = @(Get-SdpAccountDirectory -Settings $Settings -SecureToken $SecureToken -RowNumber $RowNumber)
    $availableNames = @($directory | ForEach-Object { $_['name'] } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)

    $matched = $null
    $targetLower   = $trimmed.ToLowerInvariant()
    $targetCompact = Get-CompactAlphaNumKey -Value $trimmed

    # 1. Exact case-insensitive match on id or name
    foreach ($entry in $directory) {
        if (($entry['id'] -and $entry['id'].ToLowerInvariant() -eq $targetLower) -or
            ($entry['name'] -and $entry['name'].ToLowerInvariant() -eq $targetLower)) {
            $matched = $entry
            break
        }
    }

    # 2. Whitespace/punctuation-insensitive match (e.g. "J & B Medicals" -> "J&B Medicals")
    if ($null -eq $matched -and $targetCompact) {
        $compactHits = @($directory | Where-Object { (Get-CompactAlphaNumKey -Value $_['name']) -eq $targetCompact })
        if ($compactHits.Count -eq 1) {
            $matched = $compactHits[0]
        }
    }

    # 3. Unambiguous singular/plural or prefix/contains match (e.g. "J&B Medical" -> "J&B Medicals", "BFL(Brand For Less)" -> "Brand For Less" / "BFL")
    if ($null -eq $matched -and $targetCompact.Length -ge 3) {
        $fuzzyHits = @($directory | Where-Object {
            $cKey = Get-CompactAlphaNumKey -Value $_['name']
            $cKey -and (
                $cKey.StartsWith($targetCompact) -or
                $targetCompact.StartsWith($cKey) -or
                $cKey.Contains($targetCompact) -or
                ($cKey.Length -ge 3 -and $targetCompact.Contains($cKey))
            )
        })
        if ($fuzzyHits.Count -eq 1) {
            $matched = $fuzzyHits[0]
        }
    }

    # 4. Targeted server-side search on /api/v3/accounts (handles MSP instances with >100 accounts and parenthetical names like "BFL(Brand For Less)")
    if ($null -eq $matched) {
        $acctEndpoint = if ($Settings.Endpoints.ContainsKey('Accounts') -and $Settings.Endpoints.Accounts) {
            [string]$Settings.Endpoints.Accounts
        } else { '/api/v3/accounts' }

        $searchTerms = [System.Collections.Generic.List[string]]::new()
        $addTerm = {
            param([string]$T)
            $clean = ($T.Trim() -replace '\s+', ' ')
            if ($clean.Length -ge 2 -and -not $searchTerms.Contains($clean)) { $searchTerms.Add($clean) }
        }
        & $addTerm $trimmed
        # Split parenthetical aliases like "BFL(Brand For Less)" -> "BFL", "Brand For Less"
        foreach ($part in ($trimmed -split '[\(\)\[\]\/]+')) { & $addTerm $part }
        foreach ($tok in ($trimmed -split '[\s\(\)\[\]\/,-]+')) {
            if ($tok.Length -ge 3) { & $addTerm $tok }
        }

        foreach ($term in $searchTerms) {
            $sResp = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' -EndpointPath $acctEndpoint `
                -InputData @{ list_info = @{ row_count = 25; start_index = 1; search_criteria = @{ field = 'name'; condition = 'contains'; value = $term } } } `
                -SecureToken $SecureToken -Idempotent -RowNumber $RowNumber -Operation 'SEARCH_ACCOUNT'

            if ($sResp.HttpStatusCode -in @(401, 403, 404)) { break }
            if ($sResp.Success -and $null -ne $sResp.Body -and $sResp.Body.PSObject.Properties['accounts']) {
                $foundList = [System.Collections.Generic.List[hashtable]]::new()
                foreach ($a in @($sResp.Body.accounts)) {
                    if ($null -eq $a) { continue }
                    $aId   = Get-SafePropString -Obj $a -Name 'id'
                    $aName = Get-SafePropString -Obj $a -Name 'name'
                    if ($aId -or $aName) { $foundList.Add(@{ id = $aId; name = $aName }) }
                }
                if ($foundList.Count -eq 1) {
                    $matched = $foundList[0]
                    break
                }
                if ($foundList.Count -gt 1) {
                    $exact = @($foundList | Where-Object {
                        $ck = Get-CompactAlphaNumKey -Value $_['name']
                        $ck -eq $targetCompact -or ($ck.Length -ge 3 -and $targetCompact.Contains($ck))
                    })
                    if ($exact.Count -eq 1) {
                        $matched = $exact[0]
                        break
                    }
                    $availableNames = @(@($availableNames) + @($foundList | ForEach-Object { $_['name'] } | Where-Object { $_ }) | Select-Object -Unique)
                }
            }
        }
    }

    $candidates = [System.Collections.Generic.List[hashtable]]::new()
    $matchedId = ''
    $matchedName = ''
    if ($null -ne $matched) {
        $matchedId   = [string]$matched['id']
        $matchedName = [string]$matched['name']
        if ($matchedId)   { $candidates.Add(@{ id = $matchedId }) }
        if ($matchedName) { $candidates.Add(@{ name = $matchedName }) }
        Write-AutomationLog -Level 'INFO' -Message "Resolved Account '$trimmed' -> id='$matchedId' name='$matchedName'" -RowNumber $RowNumber -Operation 'LOOKUP_ACCOUNT'
    }

    $result = [pscustomobject]@{
        Matched        = ($null -ne $matched)
        MatchedId      = $matchedId
        MatchedName    = $matchedName
        Candidates     = $candidates.ToArray()
        AvailableNames = $availableNames
    }
    $script:AccountLookupCache[$cacheKey] = $result
    return $result
}

function Get-CreateIdempotencyKey {
    [CmdletBinding()]
    param([Parameter(Mandatory)][pscustomobject]$Record)

    $acct = if ($Record.PSObject.Properties['Account']) { [string]$Record.Account } else { '' }
    $createdRaw = if ($Record.PSObject.Properties['CreatedDateTime']) { [string]$Record.CreatedDateTime } else { '' }
    $createdDay = if ($createdRaw.Trim().Length -ge 10) { $createdRaw.Trim().Substring(0, 10) } else { $createdRaw.Trim() }

    $raw = "{0}|{1}|{2}|{3}|{4}" -f (
        $acct.Trim().ToLowerInvariant(),
        ([string]$Record.Subject).Trim().ToLowerInvariant(),
        ([string]$Record.Requester).Trim().ToLowerInvariant(),
        ([string]$Record.RequesterEmail).Trim().ToLowerInvariant(),
        $createdDay.ToLowerInvariant()
    )

    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($raw)
        $hash  = $sha.ComputeHash($bytes)
        return ([System.BitConverter]::ToString($hash)).Replace('-', '').ToLowerInvariant()
    }
    finally { $sha.Dispose() }
}

function Get-IdempotencyLedger {
    [CmdletBinding()]
    param([string]$LedgerPath)

    if (-not [string]::IsNullOrWhiteSpace($LedgerPath) -and (Test-Path -LiteralPath $LedgerPath)) {
        try {
            $raw = Get-Content -LiteralPath $LedgerPath -Raw
            if (-not [string]::IsNullOrWhiteSpace($raw)) {
                $data = $raw | ConvertFrom-Json -AsHashtable
                if ($data -is [hashtable]) { return $data }
            }
        }
        catch { return @{} }
    }
    return @{}
}

function Save-IdempotencyLedger {
    [CmdletBinding()]
    param([string]$LedgerPath, [hashtable]$Ledger)

    if ([string]::IsNullOrWhiteSpace($LedgerPath)) { return }
    $dir = Split-Path -Path $LedgerPath -Parent
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    $Ledger | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $LedgerPath -Encoding UTF8
}

function Find-ExistingDuplicateTicket {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][pscustomobject]$Record,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null
    )

    $key    = Get-CreateIdempotencyKey -Record $Record
    $ledger = Get-IdempotencyLedger -LedgerPath $Settings.Paths.IdempotencyLedgerPath
    if ($ledger.ContainsKey($key)) {
        $entry = $ledger[$key]
        if ($entry -is [hashtable] -and $entry.ContainsKey('created_utc') -and $entry.ContainsKey('ticket_id')) {
            try {
                $createdAt = [datetime]::Parse(
                    [string]$entry['created_utc'],
                    [System.Globalization.CultureInfo]::InvariantCulture,
                    [System.Globalization.DateTimeStyles]::AdjustToUniversal
                )
                $cutoff = (Get-Date).ToUniversalTime().AddHours(-1 * [int]$Settings.Operations.DuplicateLookbackHours)
                if ($createdAt -ge $cutoff) {
                    return [pscustomobject]@{ IsDuplicate = $true; ExistingTicketId = [string]$entry['ticket_id']; Source = 'LocalIdempotencyLedger' }
                }
            }
            catch {
                # Ignore malformed ledger timestamp and fall back to live search
            }
        }
    }

    $searchPayload = @{
        list_info = @{
            row_count       = 5
            start_index     = 1
            search_criteria = @{ field = 'subject'; condition = 'is'; value = $Record.Subject }
        }
    }

    $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'GET' -EndpointPath $Settings.Endpoints.Requests `
        -InputData $searchPayload -SecureToken $SecureToken -Idempotent -RowNumber $Record.RowNumber -Operation 'CREATE_DUP_CHECK'

    $expectedAcct = if ($Record.PSObject.Properties['Account']) { ([string]$Record.Account).Trim().ToLowerInvariant() } else { '' }

    if ($resp.Success -and $null -ne $resp.Body -and $resp.Body.PSObject.Properties['requests']) {
        foreach ($req in @($resp.Body.requests)) {
            if ($null -eq $req) { continue }
            $statusProp = $req.PSObject.Properties['status']
            $statusObj  = if ($null -ne $statusProp) { $statusProp.Value } else { $null }
            $nameProp   = if ($null -ne $statusObj) { $statusObj.PSObject.Properties['name'] } else { $null }
            $reqStatus  = if ($null -ne $nameProp) { [string]$nameProp.Value } else { '' }

            $acctProp   = $req.PSObject.Properties['account']
            $acctObj    = if ($null -ne $acctProp) { $acctProp.Value } else { $null }
            $acctNameP  = if ($null -ne $acctObj) { $acctObj.PSObject.Properties['name'] } else { $null }
            $reqAcct    = if ($null -ne $acctNameP) { ([string]$acctNameP.Value).Trim().ToLowerInvariant() } else { '' }

            if ($expectedAcct -and $reqAcct -and ($reqAcct -ne $expectedAcct)) {
                continue
            }

            $idProp = $req.PSObject.Properties['id']
            $reqId  = if ($null -ne $idProp) { [string]$idProp.Value } else { '' }
            if ($reqId -and $reqStatus -notin @('Closed', 'Cancelled', 'Resolved')) {
                return [pscustomobject]@{ IsDuplicate = $true; ExistingTicketId = $reqId; Source = 'ManageEngineLiveSearch' }
            }
        }
    }

    return [pscustomobject]@{ IsDuplicate = $false; ExistingTicketId = ''; Source = '' }
}

function New-SdpTicket {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][pscustomobject]$Record,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter()][System.Security.SecureString]$SecureToken = $null
    )

    if ($Settings.Operations.PreventDuplicateCreate) {
        $dup = Find-ExistingDuplicateTicket -Record $Record -Settings $Settings -SecureToken $SecureToken
        if ($dup.IsDuplicate) {
            return [pscustomobject]@{
                ExecutionStatus = 'SKIPPED'
                TicketId        = $dup.ExistingTicketId
                ApiStatusCode   = 200
                ResultMessage   = "Duplicate prevented ($($dup.Source)). Existing Ticket ID: $($dup.ExistingTicketId)."
                ErrorDetails    = ''
            }
        }
    }

    $requestObj = @{ subject = $Record.Subject }
    if (-not [string]::IsNullOrWhiteSpace([string]$Record.Description)) { $requestObj.description = $Record.Description }

    # MSP Account support (e.g., J&B Medicals)
    $rawAccountName = ''
    $includeAccount = if ($Settings.Operations.ContainsKey('IncludeAccountInCreate')) { [bool]$Settings.Operations.IncludeAccountInCreate } else { $true }
    if ($includeAccount -and $Record.PSObject.Properties['Account'] -and -not [string]::IsNullOrWhiteSpace([string]$Record.Account)) {
        $rawAccountName = (([string]$Record.Account).Trim() -replace '\s+', ' ')
        $requestObj.account = @{ name = $rawAccountName }
    }

    # Requester identifier handling (EmailFirst avoids employee-ID vs display-name conflict in SDP v3)
    $pref = if ($Settings.Operations.ContainsKey('RequesterIdentifierPreference')) { [string]$Settings.Operations.RequesterIdentifierPreference } else { 'EmailFirst' }
    $reqName  = ([string]$Record.Requester).Trim()
    $reqEmail = ([string]$Record.RequesterEmail).Trim()
    $requesterObj = @{}
    if ($pref -eq 'EmailFirst' -and -not [string]::IsNullOrWhiteSpace($reqEmail)) {
        $requesterObj.email_id = $reqEmail
    }
    elseif ($pref -eq 'NameOnly' -and -not [string]::IsNullOrWhiteSpace($reqName)) {
        $requesterObj.name = $reqName
    }
    else {
        if (-not [string]::IsNullOrWhiteSpace($reqName))  { $requesterObj.name     = $reqName }
        if (-not [string]::IsNullOrWhiteSpace($reqEmail)) { $requesterObj.email_id = $reqEmail }
    }
    if ($requesterObj.Count -gt 0) { $requestObj.requester = $requesterObj }

    if (-not [string]::IsNullOrWhiteSpace([string]$Record.Priority))    { $requestObj.priority    = @{ name = $Record.Priority } }
    if ($Record.PSObject.Properties['Group'] -and -not [string]::IsNullOrWhiteSpace([string]$Record.Group)) {
        $requestObj.group = @{ name = ([string]$Record.Group).Trim() }
    }
    if ($Record.PSObject.Properties['Mode'] -and -not [string]::IsNullOrWhiteSpace([string]$Record.Mode)) {
        $requestObj.mode = @{ name = ([string]$Record.Mode).Trim() }
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$Record.Category))    { $requestObj.category    = @{ name = $Record.Category } }
    if (-not [string]::IsNullOrWhiteSpace([string]$Record.Subcategory)) { $requestObj.subcategory = @{ name = $Record.Subcategory } }
    if ($Record.PSObject.Properties['Item'] -and -not [string]::IsNullOrWhiteSpace([string]$Record.Item)) {
        $requestObj.item = @{ name = [string]$Record.Item }
    }
    if ($Record.PSObject.Properties['Site'] -and -not [string]::IsNullOrWhiteSpace([string]$Record.Site)) {
        $requestObj.site = @{ name = [string]$Record.Site }
    }
    if ($Record.PSObject.Properties['Status'] -and -not [string]::IsNullOrWhiteSpace([string]$Record.Status)) {
        $requestObj.status = @{ name = [string]$Record.Status }
    }

    # Resolve Technician (handles employee IDs like 1003795, login names, emails, or display names)
    $techCandidates = @()
    if (-not [string]::IsNullOrWhiteSpace([string]$Record.Technician)) {
        $resolvedTech = Resolve-SdpTechnician `
            -TechnicianValue ([string]$Record.Technician) `
            -Settings $Settings `
            -SecureToken $SecureToken `
            -RequesterValue $reqName `
            -RequesterEmail $reqEmail `
            -RowNumber $Record.RowNumber
        if ($null -ne $resolvedTech -and $resolvedTech.Candidates.Count -gt 0) {
            $techCandidates = @($resolvedTech.Candidates)
            $requestObj.technician = $techCandidates[0]
        }
    }

    # Optional custom UDF mapping (Environment, RootCause, ResolvedBy)
    if ($Settings.Operations.ContainsKey('UdfFieldMap') -and $Settings.Operations.UdfFieldMap -is [hashtable]) {
        $udfFields = @{}
        foreach ($logicalKey in $Settings.Operations.UdfFieldMap.Keys) {
            $udfApiKey = [string]$Settings.Operations.UdfFieldMap[$logicalKey]
            if (-not [string]::IsNullOrWhiteSpace($udfApiKey) -and $Record.PSObject.Properties[$logicalKey]) {
                $val = ([string]$Record.$logicalKey).Trim()
                if (-not [string]::IsNullOrWhiteSpace($val)) {
                    $udfFields[$udfApiKey] = $val
                }
            }
        }
        if ($udfFields.Count -gt 0) {
            $requestObj.udf_fields = $udfFields
        }
    }

    $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $Settings.Endpoints.Requests `
        -InputData @{ request = $requestObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'CREATE'

    # If SDP rejected account (HTTP 400 / 4001 field: account), resolve exact SDP account from /api/v3/accounts or recent requests and retry
    $resolvedAccountLabel = ''
    $accountErrorHint = ''
    $shouldResolveAccount = if ($Settings.Operations.ContainsKey('ResolveAccountFromSdp')) { [bool]$Settings.Operations.ResolveAccountFromSdp } else { $true }
    if (-not $resp.Success -and $shouldResolveAccount -and $rawAccountName -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'field:\s*account')) {
        $resolvedAcct = Resolve-SdpAccount -AccountValue $rawAccountName -Settings $Settings -SecureToken $SecureToken -RowNumber $Record.RowNumber
        if ($resolvedAcct.Matched -and $resolvedAcct.Candidates.Count -gt 0) {
            foreach ($acctCand in $resolvedAcct.Candidates) {
                $requestObj.account = $acctCand
                $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $Settings.Endpoints.Requests `
                    -InputData @{ request = $requestObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'CREATE'
                if ($resp.Success -or ($resp.Message -notmatch 'field:\s*account')) {
                    $resolvedAccountLabel = $resolvedAcct.MatchedName
                    break
                }
            }
        }

        if (-not $resp.Success -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'field:\s*account')) {
            $sampleValid = if ($resolvedAcct.AvailableNames.Count -gt 0) {
                $shown = @($resolvedAcct.AvailableNames | Select-Object -First 15) -join ', '
                " Valid SDP accounts found: [$shown]"
            } else {
                ' Verify the Account cell in Excel matches an exact active Account name in ManageEngine SDP.'
            }
            $accountErrorHint = "Invalid Account '$rawAccountName' in Excel Row $($Record.RowNumber).$sampleValid"
            Write-AutomationLog -Level 'ERROR' -Message $accountErrorHint -RowNumber $Record.RowNumber -Operation 'CREATE'
        }
    }

    # If SDP rejected optional group/mode/site/item/subcategory/category on a specific account, retry cleanly without the rejected optional field
    for ($optTry = 0; $optTry -lt 4; $optTry++) {
        if (-not $resp.Success -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'field:\s*(group|mode|site|item)')) {
            $badField = $Matches[1].ToLowerInvariant()
            if ($requestObj.ContainsKey($badField)) {
                Write-AutomationLog -Level 'WARN' -Message "Optional field '$badField' rejected by SDP for account '$rawAccountName'. Retrying CREATE without '$badField'." -RowNumber $Record.RowNumber -Operation 'CREATE'
                $requestObj.Remove($badField)
                $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $Settings.Endpoints.Requests `
                    -InputData @{ request = $requestObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'CREATE'
                continue
            }
        }
        break
    }

    # If SDP rejected only the technician identifier format (HTTP 400 / 4001 field: technician), try alternate resolved representations
    $unassignedFallbackUsed = $false
    if (-not $resp.Success -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'field:\s*technician')) {
        if ($techCandidates.Count -gt 1) {
            for ($idx = 1; $idx -lt $techCandidates.Count; $idx++) {
                $requestObj.technician = $techCandidates[$idx]
                $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $Settings.Endpoints.Requests `
                    -InputData @{ request = $requestObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'CREATE'
                if ($resp.Success -or ($resp.Message -notmatch 'field:\s*technician')) {
                    break
                }
            }
        }

        $allowUnassignedFallback = if ($Settings.Operations.ContainsKey('FallbackCreateUnassignedOnInvalidTechnician')) {
            [bool]$Settings.Operations.FallbackCreateUnassignedOnInvalidTechnician
        } else { $true }

        if (-not $resp.Success -and $allowUnassignedFallback -and $resp.HttpStatusCode -eq 400 -and ($resp.Message -match 'field:\s*technician')) {
            Write-AutomationLog -Level 'WARN' -Message "Technician '$($Record.Technician)' rejected by SDP for account '$rawAccountName'. Retrying CREATE unassigned." -RowNumber $Record.RowNumber -Operation 'CREATE'
            $requestObj.Remove('technician')
            $resp = Invoke-SdpApiRequest -Settings $Settings -Method 'POST' -EndpointPath $Settings.Endpoints.Requests `
                -InputData @{ request = $requestObj } -SecureToken $SecureToken -RowNumber $Record.RowNumber -Operation 'CREATE'
            if ($resp.Success) {
                $unassignedFallbackUsed = $true
            }
        }
    }

    if (-not $resp.Success) {
        $errDetail = if ($accountErrorHint) { "$($resp.Message) | $accountErrorHint" } else { $resp.Message }
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = ''; ApiStatusCode = $resp.HttpStatusCode
            ResultMessage = 'Ticket creation failed.'; ErrorDetails = $errDetail
        }
    }

    $reqProp   = if ($null -ne $resp.Body) { $resp.Body.PSObject.Properties['request'] } else { $null }
    $reqObj    = if ($null -ne $reqProp) { $reqProp.Value } else { $null }
    $idProp    = if ($null -ne $reqObj) { $reqObj.PSObject.Properties['id'] } else { $null }
    $createdId = if ($null -ne $idProp -and $null -ne $idProp.Value) { [string]$idProp.Value } else { '' }

    if ([string]::IsNullOrWhiteSpace($createdId)) {
        return [pscustomobject]@{
            ExecutionStatus = 'FAILED'; TicketId = ''; ApiStatusCode = $resp.HttpStatusCode
            ResultMessage = 'API returned HTTP 2xx but did not return a created Ticket ID.'; ErrorDetails = 'Unverified ticket creation response.'
        }
    }

    $key    = Get-CreateIdempotencyKey -Record $Record
    $ledger = Get-IdempotencyLedger -LedgerPath $Settings.Paths.IdempotencyLedgerPath
    $ledger[$key] = @{ ticket_id = $createdId; created_utc = (Get-Date).ToUniversalTime().ToString('o') }
    Save-IdempotencyLedger -LedgerPath $Settings.Paths.IdempotencyLedgerPath -Ledger $ledger

    $msg = if ($unassignedFallbackUsed) {
        "Ticket created (unassigned — SDP rejected technician '$($Record.Technician)'). Ticket ID: $createdId"
    } else {
        "Ticket created successfully. Ticket ID: $createdId"
    }

    return [pscustomobject]@{
        ExecutionStatus = 'SUCCESS'; TicketId = $createdId; ApiStatusCode = $resp.HttpStatusCode
        ResultMessage = $msg; ErrorDetails = ''
    }
}

Export-ModuleMember -Function @('New-SdpTicket', 'Find-ExistingDuplicateTicket', 'Get-CreateIdempotencyKey', 'Resolve-SdpTechnician', 'Resolve-SdpAccount')

# SIG # Begin signature block
# MIIF6QYJKoZIhvcNAQcCoIIF2jCCBdYCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCD0uYqJS/deqJsX
# 4cvt+gBFuwS840lo2hPGXISTEsK2daCCA0IwggM+MIICJqADAgECAhBlaJYan8UY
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
# hvcNAQkEMSIEIN7bL2hH6bjtqcl38fkKHXTk/IxsuadDKt+nfW0qJdNAMA0GCSqG
# SIb3DQEBAQUABIIBAHj6Fc98LlVsbezinDwRC8z3rOf0XetVmkVjRBKa2rJGPnQv
# qkb6Y25XBzeQiWZwa/7wHhEMzsFTaovFzHC3IznN558/ENg70Vl36NzHOblKVUUX
# yXrN5DoyfHjLEoPWoGDbajkqzlAWMDzHueOzjOR7Yy52oefx0xmK7/5JuOL5oxTw
# G1MjLsqf12VP95dqhyewROkMM1HcW3MBTzeUo0EEVZ/y+q8VeGzjJbsRfi7J7jpS
# BPxuKKVnxGDyxSCviyuC88QlvqKr6VI9i3pzHsLUJYKSzOMgH6OFxW5ehO/t9zNf
# 8T+7X6FB++IVQ3l4ssYsnmChwqs4CCqq5JvQzIU=
# SIG # End signature block
