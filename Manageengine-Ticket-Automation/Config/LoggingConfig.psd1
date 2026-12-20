@{
    MinimumLevel      = 'INFO'
    WriteToConsole    = $true
    WriteToJsonLines  = $true
    RetentionDays     = 30
    MaxLogFileSizeMB  = 25
    RedactFields      = @(
        'authtoken',
        'Authorization',
        'SDP_API_TOKEN',
        'SDP_IIS_TRIGGER_KEY',
        'Password',
        'Secret',
        'Requester_Email'
    )
}
