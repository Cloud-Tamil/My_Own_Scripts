# ManageEngine Ticket Automation (PowerShell 7 + Python 3)

Automates ManageEngine ServiceDesk Plus v3 (`https://iassure.3i-infotech.com`) ticket workflows directly from `MyTickets.xlsx` (`SDP Operations` worksheet): **Create**, **Add Worklog**, **Move to On Hold**, **Update Description**, **Resolve**, **Close**, and **Full Lifecycle**.

---

## Key Features

- **Automatic `Ticket_ID` Write-Back**: After creating tickets, the new SDP `Ticket_ID` (and status) is automatically written back into `MyTickets.xlsx` (keep `MyTickets.xlsx` closed in Excel while running so it can save).
- **Master-Row Support (Zero Manual Editing)**: You can keep `Operation = CREATE` with all columns filled (`Worklog_Description`, `Worklog_Time`, `OnHold_Reason`, `Resolution`, `Closure_Code`, `status_change_comments` / `Closure_Comments`, `Approved = YES`) and run `create`, `worklog`, `on-hold`, `resolve`, `close`, or `lifecycle` directly—the tool automatically reuses the ticket's `Ticket_ID`!
- **Smart SDP Field Resolution**:
  - Resolves employee IDs (e.g. `1003795`) via `/api/v3/users` -> SDP user `id` (no `HTTP 403` noise).
  - Resolves `Account` spacing/parenthetical differences (e.g. `BFL(Brand For Less)` -> exact SDP account ID/name) via `/api/v3/accounts`.
  - Supports both `Closure_Comments` and `status_change_comments` column headers, plus `Group` and `Mode`.
  - Multi-fallback payloads for Worklog (`hours/minutes` + milliseconds + owner fallback), On Hold (`On Hold` / `Onhold` / `On-Hold` + note fallback), Resolution (`/resolutions` + inline fallback), and Closure (`/close` + status-update fallback).

---

## Part 1 — One-Time Setup on Windows

### 0. Install Prerequisites (PowerShell 7, Windows Terminal & ImportExcel)
If not already installed on your Windows PC, install **PowerShell 7** and **Windows Terminal** first:
```powershell
winget install --id Microsoft.PowerShell --source winget
winget install --id Microsoft.WindowsTerminal --source winget
```

Then open **PowerShell 7 (`pwsh`)** inside **Windows Terminal** (do not use PowerShell ISE for interactive prompts) and install the `ImportExcel` module:
```powershell
Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber
```

### 1. Go to Your Project Folder
```powershell
Set-Location "C:\Users\1003795\Downloads\ManageEngine-Ticket-Automation"
```

### 2. Sign All PowerShell Scripts (Run Once & After Any Code Update)
Required on corporate `AllSigned` Windows PCs:
```powershell
.\Run-Automation.cmd sign
```

### 3. Save Your ManageEngine SDP API Token Locally (Never Store in Code)
Run these 3 lines and paste your SDP API token when prompted (works for both PowerShell & Python):
```powershell
$s = Read-Host 'Paste SDP API Token' -AsSecureString
[Environment]::SetEnvironmentVariable('SDP_API_TOKEN', ([System.Net.NetworkCredential]::new('', $s).Password).Trim(), 'User')
[bool]([Environment]::GetEnvironmentVariable('SDP_API_TOKEN', 'User'))
```
*(Should print `True`. Close and reopen PowerShell once after saving so Python also sees `SDP_API_TOKEN`.)*

Optional PowerShell-only DPAPI encrypted file alternative:
```powershell
$s = Read-Host 'Paste SDP API Token' -AsSecureString
Export-Clixml -LiteralPath '.\Config\sdp-token.secret.xml' -InputObject $s
Test-Path '.\Config\sdp-token.secret.xml'
```

### 4. Test Live Connection
```powershell
.\Run-Automation.cmd test-connection
```
Expected output: `Connected : True`, `HttpStatusCode : 200`, `SdpStatusCode : 2000`.

---

## Part 2 — Validate `MyTickets.xlsx` Before Running

Close `MyTickets.xlsx` in Microsoft Excel first so Ticket IDs can be written back automatically, then run:
```powershell
.\Run-Automation.cmd extract
.\Run-Automation.cmd validate
.\Run-Automation.cmd dry-run
```

---

## Part 3 — Exact Commands for Every Ticket Action (PowerShell 7)

### A. Create All Tickets (`CREATE` Rows)
Creates all new tickets, skips already-created ones, prints a table of every `Ticket_ID`, and writes the `Ticket_ID`s back into `MyTickets.xlsx`:
```powershell
.\Run-Automation.cmd create
```

### B. Add Worklog (`Worklog_Description` + `Worklog_Time` + optional `Worklog_Start and End Time`)
Works on `ADD_WORKLOG` rows **and** on `CREATE` rows that already have a ticket created. If your Excel sheet includes `Worklog_Start and End Time` (e.g. `06-12-2026 17:00:00 / 06-12-2026 19:00:00`) or separate `Worklog_Start_Time` & `Worklog_End_Time` columns, those exact local timestamps are converted to SDP epoch milliseconds and posted with `start_time`, `end_time`, and `include_nonoperational_hours = true`:
```powershell
.\Run-Automation.cmd worklog
```

### C. Move Ticket(s) to On Hold
Moves all tickets in `MyTickets.xlsx` to **On Hold** (or only the specific rows where `OnHold_Reason` is filled if you marked specific rows):
```powershell
# Move all tickets in MyTickets.xlsx to On Hold
.\Run-Automation.cmd on-hold

# Move all tickets to On Hold with a custom reason
.\Run-Automation.cmd on-hold -OnHoldReason "Waiting for customer confirmation"

# Move only ONE specific Ticket ID to On Hold
.\Run-Automation.cmd on-hold -TicketId "958446" -OnHoldReason "Waiting for customer confirmation"
```

### D. Update Ticket Description
```powershell
.\Run-Automation.cmd update
```

### E. Resolve Ticket(s) (`Resolution` + `Approved = YES`)
```powershell
.\Run-Automation.cmd resolve -ApproveDestructive -ApprovalReference "INC-2026-0412"
```

### F. Close Ticket(s) (`Closure_Code` / `status_change_comments` + `Approved = YES`)
```powershell
.\Run-Automation.cmd close -ApproveDestructive -ApprovalReference "INC-2026-0412"
```

### G. All-in-One Full Lifecycle (Create -> Worklog -> On Hold / Resolve -> Close)
Creates any missing tickets (or resumes already-created open tickets), adds worklog, resolves, and closes every row in one command:
```powershell
.\Run-Automation.cmd lifecycle -ApproveDestructive -ApprovalReference "INC-2026-0412"
```
*(If a row has `OnHold_Reason` filled and `Resolution`/`Closure` left blank, `lifecycle` moves it to **On Hold** after adding the worklog.)*

### H. Run Mixed Operations in One Batch (`FULL_EXECUTION`)
```powershell
.\Run-Automation.cmd run -Mode FULL_EXECUTION -ApproveDestructive -ApprovalReference "INC-2026-0412"
```

*(Note: `-ApprovalReference` accepts any audit reference—Incident ID like `"INC-2026-0412"` or Change ID.)*

---

## Part 4 — Add New Rows to `MyTickets.xlsx` via Command Line

You can add rows directly in Microsoft Excel **or** from PowerShell:

```powershell
# Add a new CREATE row
.\Run-Automation.cmd add-row -Operation CREATE -Account "J&B Medicals" -Requester "1003795" -RequesterEmail "Tamilselvan.m@3i-infotech.com" -Group "Cloud" -Mode "E-Mail" -Category "Cloud" -Subcategory "OCI" -Item "Virtual Machine" -Site "Common Site" -Priority "P4" -Subject "J&B || OCI || Health Check Event for Windows Servers" -Description "Daily Windows server health check." -Technician "1003795" -WorklogDescription "Checked CPU, memory, disk and event logs." -WorklogTime "1:00" -Status "Open" -Approved "YES"

# Add a dedicated ON_HOLD row for an existing Ticket ID
.\Run-Automation.cmd add-row -Operation ON_HOLD -TicketId "12345" -OnHoldReason "Waiting for customer confirmation"

# Add a dedicated ADD_WORKLOG row for an existing Ticket ID
.\Run-Automation.cmd add-row -Operation ADD_WORKLOG -TicketId "12345" -Technician "1003795" -WorklogDescription "Completed monitoring check." -WorklogTime "1:00"

# Add a dedicated CLOSE row for an existing Ticket ID
.\Run-Automation.cmd add-row -Operation CLOSE -TicketId "12345" -Resolution "Completed check with no alerts." -ClosureCode "Success" -ClosureComments "Confirmed with customer and closed." -Approved "YES"
```

---

## Part 5 — Required Excel Columns by Operation

| `Operation` | `Ticket_ID` | Mandatory Columns | Approval Flag Needed? |
|---|---|---|---|
| `CREATE` | Blank (auto-filled after creation) | `Subject`, plus `Requester` or `Requester_Email` (`Account`, `Group`, `Mode`, `Category`, `Subcategory`, `Item`, `Site`, `Priority`, `Technician`, `Status` supported) | No |
| `ADD_WORKLOG` | Numeric ID (or auto-resolved on master row) | `Worklog_Description`, plus `Worklog_Time` (e.g. `1:00`) and/or `Worklog_Start and End Time` (e.g. `06-12-2026 17:00:00 / 06-12-2026 19:00:00`) | No |
| `ON_HOLD` | Numeric ID (or auto-resolved on master row) | `OnHold_Reason` | No |
| `UPDATE_DESCRIPTION` | Numeric ID (or auto-resolved on master row) | `Description` | No |
| `UPDATE_RESOLUTION` | Numeric ID (or auto-resolved on master row) | `Resolution` | No |
| `RESOLVE` | Numeric ID (or auto-resolved on master row) | `Resolution`, `Approved = YES` | **Yes** |
| `CLOSE` | Numeric ID (or auto-resolved on master row) | `Approved = YES` (`Resolution` must exist on ticket or row; accepts `Closure_Comments` or `status_change_comments`) | **Yes** |

---

## Part 6 — Zero-Dependency Python 3 Alternative

Works even if `pwsh` or `ImportExcel` is unavailable (uses Python 3 standard library only):

```powershell
# Test connection & inspect workbook
.\Run-Automation.cmd py-test-connection
.\Run-Automation.cmd py-discover
.\Run-Automation.cmd py-extract
.\Run-Automation.cmd py-validate

# Safe preview
.\Run-Automation.cmd py-run --mode DRY_RUN

# Individual actions
.\Run-Automation.cmd py-run --mode CREATE_ONLY
.\Run-Automation.cmd py-run --mode WORKLOG_ONLY
.\Run-Automation.cmd py-run --mode ON_HOLD_ONLY
.\Run-Automation.cmd py-run --mode UPDATE_ONLY
.\Run-Automation.cmd py-run --mode RESOLVE_ONLY --approve-destructive --approval-reference "INC-2026-0412"
.\Run-Automation.cmd py-run --mode CLOSE_ONLY --approve-destructive --approval-reference "INC-2026-0412"

# Full lifecycle (Create -> Worklog -> On Hold / Resolve -> Close)
.\Run-Automation.cmd py-run --mode CREATE_AND_LIFECYCLE --approve-destructive --approval-reference "INC-2026-0412"

# Export live tickets from ManageEngine SDP to JSON & CSV
.\Run-Automation.cmd py-export-sdp --limit 100
```

---

## Part 7 — Troubleshooting Quick Reference

| Issue | Cause | Fix |
|---|---|---|
| Only some rows create; another fails with `field: account` | Account spelling in Excel (e.g. `BFL(Brand For Less)`) differs slightly from SDP's exact account name | Copy latest `Config\Settings.psd1` & `Modules\TicketCreation.psm1`, run `.\Run-Automation.cmd sign`, then `.\Run-Automation.cmd create`. It auto-resolves account variants via `/api/v3/accounts` and prints valid SDP account names if no match exists. |
| `worklog`, `on-hold`, `resolve`, or `close` skipped rows | Older code required manually changing `Operation` and pasting `Ticket_ID` | Copy latest `Scripts\Main.ps1`, `Modules\*.psm1`, and `Run-Automation.cmd`, run `.\Run-Automation.cmd sign`. Now `worklog`, `on-hold`, `resolve`, `close`, and `lifecycle` work directly on your master rows and auto-fill `Ticket_ID`. |
| `Could not write Ticket_ID back to Excel` | `MyTickets.xlsx` is currently open in Microsoft Excel | Close `MyTickets.xlsx` in Excel before running `create` or `lifecycle`. |
| `not digitally signed` | Script was updated on an `AllSigned` PC | Run `.\Run-Automation.cmd sign` after copying any updated `.ps1`/`.psm1` files. |
| `API token not found` in Python | Shell was not restarted after saving `User` env var | Close and reopen PowerShell once after saving `SDP_API_TOKEN`. |
| `PENDING_APPROVAL` on `resolve` or `close` | Missing approval flag or `Approved` column is not `YES` | Ensure `Approved = YES` in Excel and pass `-ApproveDestructive -ApprovalReference "INC-2026-0412"`. |
