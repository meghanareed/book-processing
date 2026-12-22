# scheduled_reenrich.ps1 -- one scheduled batch of re-enrichment, newest books first.
#
# Run by the "BookTools Re-enrich" scheduled task every 3 hours.  Amazon is
# limited to ~50 pages per window with a 2.5h rest, so a run per 3h uses each
# window.  Safe to fire often:
#   * exits quietly if another re-enrichment is already running (two at once
#     overwrite each other's results), including one started by the launcher
#   * when a run reports "Nothing to do." the task disables itself
# Log: <Reading>\logs\scheduled_reenrich.log   (per-run detail is in reenrich_*.log)

$ErrorActionPreference = "Continue"
$Python  = "C:\Users\megha\AppData\Local\Python\pythoncore-3.14-64\python.exe"
$RepoDir = "C:\Users\megha\book-tools"
$LogDir  = "C:\Users\megha\OneDrive\Documents\Reading\logs"
$TaskName = "BookTools Re-enrich"
$Log = Join-Path $LogDir "scheduled_reenrich.log"
New-Item -ItemType Directory -Force $LogDir | Out-Null

function Say($m) { Add-Content -Path $Log -Value ("[{0}] {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $m) }

$busy = Get-CimInstance Win32_Process -Filter "Name LIKE 'python%'" |
        Where-Object { $_.CommandLine -like "*reenrich_existing*" -and $_.ProcessId -ne $PID }
if ($busy) {
    Say ("skipped: another re-enrichment is running (process {0})" -f (($busy | ForEach-Object ProcessId) -join ", "))
    exit 0
}

Say "starting batch (--missing Description --newest-first --limit 50)"
Set-Location $RepoDir
$out = & $Python -I reenrich_existing.py --missing Description --newest-first --force `
        --retry-after-days 7 --limit 50 2>&1 | Out-String
$updated = [regex]::Match($out, "Updated\s*:\s*(\d+)").Groups[1].Value
Say ("batch finished; updated={0}" -f $(if ($updated) { $updated } else { "n/a" }))

if ($out -match "Nothing to do\.") {
    Say "nothing left to enrich -- disabling the scheduled task"
    schtasks /Change /TN $TaskName /DISABLE | Out-Null
}
