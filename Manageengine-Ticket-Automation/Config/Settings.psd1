@{
    Environment = @{
        InstanceUrl           = 'https://iassure.3i-infotech.com'
        ApiVersion            = 'v3'
        AcceptHeader          = 'application/vnd.manageengine.sdp.v3+json'
        # Store your SDP API key using Scripts\Set-SdpToken.ps1 (never hardcode secrets here)
        AuthTokenEnvVar       = 'SDP_API_TOKEN'
        EncryptedTokenPath    = ''
        AllowUntrustedSsl     = $false
    }

    Http = @{
        TimeoutSeconds        = 30
        MaxRetries            = 3
        InitialRetryDelaySec  = 2
        RetryableStatusCodes  = @(429, 502, 503, 504)
        RetryNonIdempotent    = $false
    }

    Endpoints = @{
        Requests              = '/api/v3/requests'
        RequestById           = '/api/v3/requests/{0}'
        Worklogs              = '/api/v3/requests/{0}/worklogs'
        Resolutions           = '/api/v3/requests/{0}/resolutions'
        CloseRequest          = '/api/v3/requests/{0}/close'
        Technicians           = '/api/v3/technicians'
        Users                 = '/api/v3/users'
        Accounts              = '/api/v3/accounts'
        RequestStatuses       = '/api/v3/request_statuses'
        RequestNotes          = '/api/v3/requests/{0}/notes'
        UseInlineResolution   = $false
        UseStatusUpdateClose  = $false
    }

    Operations = @{
        AllowedOperations            = @(
            'CREATE',
            'UPDATE_DESCRIPTION',
            'ADD_WORKLOG',
            'ON_HOLD',
            'UPDATE_RESOLUTION',
            'RESOLVE',
            'CLOSE'
        )
        OnHoldStatusName             = 'On Hold'
        ResolvedStatusName           = 'Resolved'
        ClosedStatusName             = 'Closed'
        DefaultClosureCode           = 'Success'
        IncludeAccountInCreate       = $true
        RequireAccountForCreate      = $false
        AutoWriteBackTicketId        = $true
        # EmailFirst avoids SDP v3 mismatch when Requester column contains an employee ID (e.g. 1003795) and Requester_Email has the email
        RequesterIdentifierPreference = 'EmailFirst'
        RequireResolutionBeforeClose = $true
        RequireApprovalForResolve    = $true
        RequireApprovalForClose      = $true
        PreventDuplicateCreate       = $true
        DuplicateLookbackHours       = 24
        IncludeWorklogBillingFields  = $false
        IncludeWorklogTechnician     = $true
        ResolveTechnicianFromSdp                  = $true
        ResolveAccountFromSdp                     = $true
        FallbackCreateUnassignedOnInvalidTechnician = $true
        AllowlistBaseDirectory                    = 'C:\Users\1003795\Downloads\Ticket_Tracker'
        # Optional: map Excel fields to SDP custom UDF API keys (leave '' if unused)
        UdfFieldMap                  = @{
            Environment = ''
            RootCause   = ''
            ResolvedBy  = ''
        }
    }

    Paths = @{
        InputDirectory        = 'C:\Users\1003795\Downloads\Ticket_Tracker'
        # Optional: set a specific file name or full path inside InputDirectory (leave '' to auto-pick latest .xlsx/.xlsm or repo MyTickets.xlsx)
        DefaultExcelFile      = ''
        OutputDirectory       = 'C:\Users\1003795\Downloads\Ticket_Tracker\Output'
        ExtractedDirectory    = 'C:\Users\1003795\Downloads\Ticket_Tracker\Extracted'
        LogDirectory          = 'C:\Users\1003795\Downloads\Ticket_Tracker\Logs'
        LockFilePath          = 'C:\Users\1003795\Downloads\Ticket_Tracker\Output\execution.lock'
        IdempotencyLedgerPath = 'C:\Users\1003795\Downloads\Ticket_Tracker\Output\idempotency-ledger.json'
    }

    ExcelColumnMap = @{
        SerialNo            = 'S.No'
        Operation           = 'Operation'
        Account             = 'Account'
        TicketId            = 'Ticket_ID'
        CreatedDateTime     = @('Created Date & Time', 'Created Date')
        Requester           = 'Requester'
        RequesterEmail      = 'Requester_Email'
        Group               = 'Group'
        Mode                = 'Mode'
        Category            = 'Category'
        Subcategory         = 'Subcategory'
        Item                = 'Item'
        Site                = 'Site'
        Priority            = 'Priority'
        Subject             = 'Subject'
        Description         = 'Description'
        Environment         = 'Environment'
        Technician          = 'Technician'
        WorklogDescription  = 'Worklog_Description'
        WorklogTime         = 'Worklog_Time'
        WorklogAddedBy      = @('Worklog added by', 'Worklog_Added_By', 'Worklog Added By')
        WorklogStartEndTime = @('Worklog_Start and End Time', 'Worklog Start and End Time', 'Worklog_Start_End_Time', 'Worklog Start & End Time')
        WorklogStartTime    = @('Worklog_Start_Time', 'Worklog Start Time')
        WorklogEndTime      = @('Worklog_End_Time', 'Worklog End Time')
        OnHoldReason        = 'OnHold_Reason'
        Status              = 'Status'
        RootCause           = 'Root Cause'
        ResolvedBy          = 'Ticket Resolved By'
        Resolution          = 'Resolution'
        ResolvedDateTime    = 'Resolved Date & Time'
        ClosureCode         = 'Closure_Code'
        ClosureComments     = @('Closure_Comments', 'status_change_comments')
        ClosedDateTime      = 'Closed Date & Time'
        ApprovalFlag        = 'Approved'
        RowCheck            = 'Row Check (auto)'
    }
}
