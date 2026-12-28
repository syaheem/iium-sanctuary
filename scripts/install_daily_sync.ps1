$ErrorActionPreference = "Stop"
$TaskName = "iium-sanctuary-daily-sync"
$Root = Split-Path $PSScriptRoot -Parent
$PyVenv = Join-Path $Root ".venv\Scripts\python.exe"
$Py = if (Test-Path $PyVenv) { $PyVenv } else { (Get-Command python -ErrorAction Stop).Source }
$Script = Join-Path $Root "sync_all.py"

$Action = New-ScheduledTaskAction -Execute $Py -Argument "`"$Script`"" -WorkingDirectory $Root
$Trigger = New-ScheduledTaskTrigger -Daily -At 7:00AM
$Settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable
$Principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Limited

Register-ScheduledTask -TaskName $TaskName -Action $Action -Trigger $Trigger -Settings $Settings -Principal $Principal -Force | Out-Null
Write-Host "Installed daily 7:00 AM local sync task '$TaskName' (runs without Antigravity or any API keys)."
