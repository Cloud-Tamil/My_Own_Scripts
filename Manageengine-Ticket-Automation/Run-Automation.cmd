@echo off
setlocal EnableExtensions

set "ROOT_DIR=%~dp0"
if "%ROOT_DIR:~-1%"=="\" set "ROOT_DIR=%ROOT_DIR:~0,-1%"

if "%~1"=="" goto :usage

set "CMD=%~1"
set "REST_ARGS="
:collect_args
shift
if "%~1"=="" goto :dispatch
set "REST_ARGS=%REST_ARGS% %1"
goto :collect_args

:dispatch
if /I "%CMD%"=="unblock"            goto :do_unblock
if /I "%CMD%"=="sign"               goto :do_sign
if /I "%CMD%"=="set-token"          goto :do_set_token
if /I "%CMD%"=="test-connection"    goto :do_test_connection
if /I "%CMD%"=="discover"           goto :do_discover
if /I "%CMD%"=="template"           goto :do_template
if /I "%CMD%"=="extract"            goto :do_extract
if /I "%CMD%"=="add-row"            goto :do_add_row
if /I "%CMD%"=="validate"           goto :do_validate
if /I "%CMD%"=="dry-run"            goto :do_dry_run
if /I "%CMD%"=="create"             goto :do_create
if /I "%CMD%"=="update"             goto :do_update
if /I "%CMD%"=="worklog"            goto :do_worklog
if /I "%CMD%"=="on-hold"            goto :do_on_hold
if /I "%CMD%"=="resolve"            goto :do_resolve
if /I "%CMD%"=="close"              goto :do_close
if /I "%CMD%"=="lifecycle"          goto :do_lifecycle
if /I "%CMD%"=="run"                goto :do_run
if /I "%CMD%"=="py-extract"         goto :do_py_extract
if /I "%CMD%"=="py-add-row"         goto :do_py_add_row
if /I "%CMD%"=="py-validate"        goto :do_py_validate
if /I "%CMD%"=="py-test-connection" goto :do_py_test_connection
if /I "%CMD%"=="py-discover"        goto :do_py_discover
if /I "%CMD%"=="py-export-sdp"      goto :do_py_export_sdp
if /I "%CMD%"=="py-run"             goto :do_py_run
goto :usage

:check_pwsh
where pwsh >nul 2>&1
if errorlevel 1 (
  echo [ERROR] PowerShell 7 ^(pwsh^) was not found in PATH.
  echo Install PowerShell 7:  winget install Microsoft.PowerShell
  echo Or run directly with Python 3:  .\Run-Automation.cmd py-validate
  exit /b 1
)
exit /b 0

:do_unblock
call :check_pwsh || exit /b 1
echo Unblocking all scripts and modules under "%ROOT_DIR%"...
pwsh -NoProfile -Command "Get-ChildItem -LiteralPath '%ROOT_DIR%' -Recurse -File | Where-Object { $_.Extension -in @('.ps1','.psm1','.psd1') } | Unblock-File; try { Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned -Force -ErrorAction Stop; Write-Host 'CurrentUser execution policy set to RemoteSigned.' -ForegroundColor Green } catch { Write-Host 'Note: Execution policy is controlled by Group Policy. Run: Run-Automation.cmd sign' -ForegroundColor Yellow }; Write-Host 'All files unblocked successfully.' -ForegroundColor Green"
exit /b %ERRORLEVEL%

:do_sign
call :check_pwsh || exit /b 1
echo Unblocking and digitally signing all PowerShell scripts and modules under "%ROOT_DIR%"...
pwsh -NoProfile -Command ^
  "$ErrorActionPreference='Stop'; " ^
  "$root='%ROOT_DIR%'; " ^
  "Get-ChildItem -LiteralPath $root -Recurse -File | Where-Object { $_.Extension -in @('.ps1','.psm1','.psd1') } | Unblock-File; " ^
  "$subj='CN=ManageEngine-Ticket-Automation Local Signing'; " ^
  "$cert=Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object { $_.Subject -eq $subj -and $_.NotAfter -gt (Get-Date).AddDays(30) } | Sort-Object NotAfter -Descending | Select-Object -First 1; " ^
  "if (-not $cert) { " ^
  "  $cert=New-SelfSignedCertificate -Type CodeSigningCert -Subject $subj -CertStoreLocation Cert:\CurrentUser\My -NotAfter (Get-Date).AddYears(3); " ^
  "  $cerPath=Join-Path $env:TEMP 'ManageEngine-Ticket-Automation-Signing.cer'; " ^
  "  Export-Certificate -Cert $cert -FilePath $cerPath -Force | Out-Null; " ^
  "  Import-Certificate -FilePath $cerPath -CertStoreLocation Cert:\CurrentUser\Root | Out-Null; " ^
  "  Import-Certificate -FilePath $cerPath -CertStoreLocation Cert:\CurrentUser\TrustedPublisher | Out-Null; " ^
  "  Remove-Item -LiteralPath $cerPath -Force -ErrorAction SilentlyContinue; " ^
  "  Write-Host ('Created and trusted local code-signing certificate: ' + $cert.Thumbprint) -ForegroundColor Cyan; " ^
  "} else { " ^
  "  $cerPath=Join-Path $env:TEMP 'ManageEngine-Ticket-Automation-Signing.cer'; " ^
  "  Export-Certificate -Cert $cert -FilePath $cerPath -Force | Out-Null; " ^
  "  Import-Certificate -FilePath $cerPath -CertStoreLocation Cert:\CurrentUser\Root | Out-Null; " ^
  "  Import-Certificate -FilePath $cerPath -CertStoreLocation Cert:\CurrentUser\TrustedPublisher | Out-Null; " ^
  "  Remove-Item -LiteralPath $cerPath -Force -ErrorAction SilentlyContinue; " ^
  "  Write-Host ('Using existing local code-signing certificate: ' + $cert.Thumbprint) -ForegroundColor Cyan; " ^
  "}; " ^
  "$files=Get-ChildItem -LiteralPath $root -Recurse -File | Where-Object { $_.Extension -in @('.ps1','.psm1') }; " ^
  "foreach ($f in $files) { " ^
  "  $sig=Set-AuthenticodeSignature -FilePath $f.FullName -Certificate $cert -HashAlgorithm SHA256; " ^
  "  if ($sig.Status -ne 'Valid') { throw ('Failed to sign ' + $f.Name + ': ' + $sig.StatusMessage) }; " ^
  "  Write-Host ('Signed: ' + $f.Name) -ForegroundColor Green; " ^
  "}; " ^
  "Write-Host ('Successfully signed ' + $files.Count + ' PowerShell files.') -ForegroundColor Green"
exit /b %ERRORLEVEL%

:do_set_token
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Set-SdpToken.ps1" %REST_ARGS%
exit /b %ERRORLEVEL%

:do_test_connection
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\TestConnection.ps1" %REST_ARGS%
exit /b %ERRORLEVEL%

:do_discover
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\DiscoverEnvironment.ps1" %REST_ARGS%
exit /b %ERRORLEVEL%

:do_template
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\New-SampleWorkbook.ps1" %REST_ARGS%
exit /b %ERRORLEVEL%

:do_extract
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\ExtractExcel.ps1" %REST_ARGS%
exit /b %ERRORLEVEL%

:do_add_row
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Add-TicketRow.ps1" %REST_ARGS%
exit /b %ERRORLEVEL%

:do_validate
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\ValidateExcel.ps1" %REST_ARGS%
exit /b %ERRORLEVEL%

:do_dry_run
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Main.ps1" -Mode DRY_RUN %REST_ARGS%
exit /b %ERRORLEVEL%

:do_create
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Main.ps1" -Mode CREATE_ONLY %REST_ARGS%
exit /b %ERRORLEVEL%

:do_update
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Main.ps1" -Mode UPDATE_ONLY %REST_ARGS%
exit /b %ERRORLEVEL%

:do_worklog
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Main.ps1" -Mode WORKLOG_ONLY %REST_ARGS%
exit /b %ERRORLEVEL%

:do_on_hold
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Main.ps1" -Mode ON_HOLD_ONLY %REST_ARGS%
exit /b %ERRORLEVEL%

:do_resolve
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Main.ps1" -Mode RESOLVE_ONLY %REST_ARGS%
exit /b %ERRORLEVEL%

:do_close
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Main.ps1" -Mode CLOSE_ONLY %REST_ARGS%
exit /b %ERRORLEVEL%

:do_lifecycle
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Main.ps1" -Mode CREATE_AND_LIFECYCLE %REST_ARGS%
exit /b %ERRORLEVEL%

:do_run
call :check_pwsh || exit /b 1
pwsh -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\Scripts\Main.ps1" %REST_ARGS%
exit /b %ERRORLEVEL%

:do_py_extract
python "%ROOT_DIR%\python\sdp_automation.py" extract %REST_ARGS%
exit /b %ERRORLEVEL%

:do_py_add_row
python "%ROOT_DIR%\python\sdp_automation.py" add-row %REST_ARGS%
exit /b %ERRORLEVEL%

:do_py_validate
python "%ROOT_DIR%\python\sdp_automation.py" validate %REST_ARGS%
exit /b %ERRORLEVEL%

:do_py_test_connection
python "%ROOT_DIR%\python\sdp_automation.py" test-connection %REST_ARGS%
exit /b %ERRORLEVEL%

:do_py_discover
python "%ROOT_DIR%\python\sdp_automation.py" discover %REST_ARGS%
exit /b %ERRORLEVEL%

:do_py_export_sdp
python "%ROOT_DIR%\python\sdp_automation.py" export-sdp %REST_ARGS%
exit /b %ERRORLEVEL%

:do_py_run
python "%ROOT_DIR%\python\sdp_automation.py" run %REST_ARGS%
exit /b %ERRORLEVEL%

:usage
echo ManageEngine ServiceDesk Plus Ticket Automation Launcher (PowerShell 7 + Python 3)
echo.
echo PowerShell commands:
echo   .\Run-Automation.cmd sign
echo   .\Run-Automation.cmd set-token -Target DpapiFile
echo   .\Run-Automation.cmd set-token -Target UserEnv
echo   .\Run-Automation.cmd test-connection
echo   .\Run-Automation.cmd discover
echo   .\Run-Automation.cmd extract
echo   .\Run-Automation.cmd add-row -Operation CREATE -Account "J&B Medicals" -Subject "..."
echo   .\Run-Automation.cmd validate
echo   .\Run-Automation.cmd dry-run
echo   .\Run-Automation.cmd create
echo   .\Run-Automation.cmd worklog
echo   .\Run-Automation.cmd on-hold
echo   .\Run-Automation.cmd update
echo   .\Run-Automation.cmd resolve -ApproveDestructive -ApprovalReference "INC-2026-0412"
echo   .\Run-Automation.cmd close -ApproveDestructive -ApprovalReference "INC-2026-0412"
echo   .\Run-Automation.cmd lifecycle -ApproveDestructive -ApprovalReference "INC-2026-0412"
echo   .\Run-Automation.cmd run -Mode FULL_EXECUTION -ApproveDestructive -ApprovalReference "INC-2026-0412"
echo.
echo Zero-dependency Python commands (works even when PowerShell AllSigned / ImportExcel is blocked):
echo   .\Run-Automation.cmd py-extract --excel MyTickets.xlsx
echo   .\Run-Automation.cmd py-add-row --operation CREATE --account "J&B Medicals" --subject "..."
echo   .\Run-Automation.cmd py-validate --excel MyTickets.xlsx
echo   .\Run-Automation.cmd py-test-connection
echo   .\Run-Automation.cmd py-discover
echo   .\Run-Automation.cmd py-export-sdp --limit 100
echo   .\Run-Automation.cmd py-run --mode DRY_RUN --excel MyTickets.xlsx
echo   .\Run-Automation.cmd py-run --mode CREATE_ONLY --excel MyTickets.xlsx
exit /b 1
