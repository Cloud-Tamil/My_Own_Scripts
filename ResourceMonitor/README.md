# Windows Server Resource Monitor (ManageEngine SDP + Outlook Alerts)

Automated monitoring for **Windows Server (OCI)** that checks **Disk (< 2 GB free)**, **CPU (80% Warning / 90% Critical)**, **Memory (80% Warning / 90% Critical)**, and **Server Shutdown / Down state**:

- Creates tickets under **J&B Medical** in **ManageEngine ServiceDesk Plus MSP (API v3)** using `Cloud Incident Template` (unassigned in Group `Cloud`).
- Adds **First Response (`Working In_Progress`)**, automatically moves the ticket to **On-Hold (`Onhold`)**, and **stops** (`$AutoCloseOnRecovery = $false`) so your team can manually add root-cause descriptions, resolution notes, and close tickets in ManageEngine.
- Sends formatted alert and recovery emails via **Outlook / Microsoft 365 SMTP** to `gcc.monitoring@3i-infotech.com`.
- Stores **no log files** on disk (console output only when run manually).

---

## Folder Structure (`C:\ResourceMonitor`)

```text
C:\ResourceMonitor\
├── Config\
│   └── ResourceMonitorConfig.ps1   # Thresholds, ManageEngine MSP (J&B Medical), SMTP & $MonitoredServers
├── Scripts\
│   ├── MonitorCommon.ps1           # Shared SDP v3 API, On-Hold auto-resolution, SMTP & email templates
│   ├── ResourceMonitor.ps1         # Disk (<2 GB), CPU (80/90%), Memory (80/90%) monitor
│   ├── ServerStatusAlert.ps1       # Local Shutdown alert (Event 1074) & Startup status update
│   └── Watch-ServerUptime.ps1      # Optional external server-down watcher (run on a central VM)
├── State\
│   └── *.json / *.lock             # Active ticket deduplication & overlap protection (no logs)
├── Secrets\
│   ├── aes.key                     # 256-bit AES key (SYSTEM + Administrators only)
│   └── secrets.json                # Encrypted API key & SMTP password (when using encrypted setup)
├── Migrate-And-Setup.ps1           # One-command Task Scheduler setup script
└── README.md
```

---

## Quick Test Before Permanent Setup

Copy the folder to `C:\ResourceMonitor`, open **PowerShell as Administrator**, and run:

```powershell
cd C:\ResourceMonitor

# 1. Verify ManageEngine API, J&B Medical Account, On-Hold status & Outlook SMTP (no ticket created)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Scripts\ResourceMonitor.ps1" -TestMode

# 2. Optional: Safe shutdown & startup simulation (does NOT shut down the server)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Scripts\ServerStatusAlert.ps1" -Action Shutdown -Simulate
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Scripts\ServerStatusAlert.ps1" -Action Startup -Simulate
```

Confirm in the console output that:
- `TEST PASS: ManageEngine SDP API connectivity & authentication succeeded.`
- `TEST INFO: On-Hold status -> ...`
- `Notification email sent to ...`

---

## Permanent Setup in Windows Task Scheduler (4 Simple Steps)

On Windows Server, permanent background monitoring runs in **Task Scheduler (`taskschd.msc`)**, not Task Manager.

### Step 1: Place the Folder at `C:\ResourceMonitor`
1. Copy your tested `ResourceMonitor` folder to **`C:\ResourceMonitor`** (do not leave it inside `Downloads`).
2. Delete any old `Logs` folder if present.

### Step 2: Confirm Settings in `Config\ResourceMonitorConfig.ps1`
Open `C:\ResourceMonitor\Config\ResourceMonitorConfig.ps1` and verify:
- `$ProjectName = "J&B"` (included in all alert/recovery email subjects, bodies, and ManageEngine tickets)
- Production thresholds are restored:
  - `$DiskFreeThresholdGB = 2`
  - `$CpuWarningPercent = 80`, `$CpuCriticalPercent = 90`
  - `$MemWarningPercent = 80`, `$MemCriticalPercent = 90`
- `$MEAccount = "J&B Medical"`
- `$MEStatusOnHold = "Onhold"` (auto-resolves `Onhold` / `On-Hold` / `On Hold`)
- `$MEOnHoldComment = "Working In_Progress"`
- `$AutoCloseOnRecovery = $false`
- `$MailFrom = "tamilselvan.m@3i-infotech.com"`, `$MailTo = "gcc.monitoring@3i-infotech.com"`

### Step 3: Register the Scheduled Tasks (One Command)
Right-click **PowerShell → Run as Administrator** and run **one** of the two options below:

- **Option A — If you already entered `$LocalMEApiKey` and `$LocalSmtpAppPassword` in `ResourceMonitorConfig.ps1` (skip prompt):**
  ```powershell
  cd C:\ResourceMonitor
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Migrate-And-Setup.ps1" -SkipCredentials
  ```

- **Option B — Recommended for production (encrypted secrets in `Secrets\secrets.json`):**
  1. Clear `$LocalMEApiKey = ""` and `$LocalSmtpAppPassword = ""` in `Config\ResourceMonitorConfig.ps1`.
  2. Run:
     ```powershell
     cd C:\ResourceMonitor
     powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Migrate-And-Setup.ps1"
     ```
  3. Paste your **ManageEngine API Key** and **Office 365 App Password** when prompted and press Enter.

This automatically registers 3 silent background tasks under **`SYSTEM`**:
1. **`OCI-ResourceMonitor`** — checks CPU, Memory, and Disk every **5 minutes**.
2. **`OCI-ServerShutdownAlert`** — creates a P1 ticket & email immediately on Windows shutdown (`Event ID 1074`).
3. **`OCI-ServerStartupRecovery`** — sends a back-online note & email 45 seconds after boot (keeps ticket On-Hold for manual closure).

> **Optional (Hard Power-Off / Crash Monitoring):** On one separate always-on Windows VM, list your target servers inside `$MonitoredServers` in `Config\ResourceMonitorConfig.ps1` and run `.\Migrate-And-Setup.ps1 -EnableUptimeWatcher` (add `-SkipCredentials` if credentials are already in config).

### Step 4: Verify in Task Scheduler (`taskschd.msc`) — What to Check Next
1. Press **Win + R**, type **`taskschd.msc`**, and press **Enter**.
2. Click **Task Scheduler Library** on the left and confirm these 3 tasks show Status **Ready**:
   - `OCI-ResourceMonitor`
   - `OCI-ServerShutdownAlert`
   - `OCI-ServerStartupRecovery`
3. Right-click **`OCI-ResourceMonitor`** → click **Run** to run one immediate background check.
4. Wait 10 seconds and press **F5 (Refresh)** — confirm **Last Run Result** is **`The operation completed successfully (0x0)`**.

You are done — you can close PowerShell and Task Scheduler. Monitoring now runs automatically in the background every 5 minutes, even when nobody is logged in.

*(Quick PowerShell verification alternative:)*
```powershell
Get-ScheduledTask -TaskName "OCI-*" | Select-Object TaskName, State
Start-ScheduledTask -TaskName "OCI-ResourceMonitor"
Start-Sleep -Seconds 10
Get-ScheduledTaskInfo -TaskName "OCI-ResourceMonitor" | Select-Object LastRunTime, LastTaskResult, NextRunTime
```

---

## Optional: Manual Task Scheduler (GUI) Setup

If you prefer creating `OCI-ResourceMonitor` manually in **`taskschd.msc`** instead of running `Migrate-And-Setup.ps1`:

1. Open **Task Scheduler** (`taskschd.msc`) → click **Create Task...**
2. **General tab:**
   - Name: `OCI-ResourceMonitor`
   - Security options: click **Change User or Group...** → type `SYSTEM` → OK
   - Check **Run with highest privileges**
3. **Triggers tab → New...:**
   - Begin the task: **On a schedule** → **One time**
   - Check **Repeat task every:** `5 minutes` for a duration of **Indefinitely**
   - Check **Enabled** → OK
4. **Actions tab → New...:**
   - Action: **Start a program**
   - Program/script: `powershell.exe`
   - Add arguments: `-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "C:\ResourceMonitor\Scripts\ResourceMonitor.ps1"`
5. **Settings tab:**
   - Check **Run task as soon as possible after a scheduled start is missed**
   - Stop the task if it runs longer than: `4 minutes`
   - If the task is already running: **Do not start a new instance** → OK

---

## Troubleshooting

| Issue | Fix |
|---|---|
| Ticket stays `Open` instead of `On-Hold` | Run `ResourceMonitor.ps1 -TestMode` to view `Available statuses` from ManageEngine, and set `$MEStatusOnHold` or `$MEStatusOnHoldId` in `Config\ResourceMonitorConfig.ps1` if your portal uses a custom name. |
| `EMAIL FAILED: Authentication unsuccessful` | Verify **Authenticated SMTP** is enabled for `tamilselvan.m@3i-infotech.com` in Microsoft 365 and use a valid **App Password**. |
| Task shows non-zero `Last Run Result` | Ensure the folder is at `C:\ResourceMonitor`, and run `ResourceMonitor.ps1` manually in Administrator PowerShell to view the exact console message. |
| Tickets not creating again after an old alert | Close/Resolve the previous ticket in ManageEngine (the script clears `State\resource_state.json` automatically on the next run), or delete `State\resource_state.json` after test runs. |
