$ErrorActionPreference = "Stop"
$TaskName = "iium-sanctuary-whatsapp-listener"
$NodePath = (Get-Command node -ErrorAction Stop).Source
$ScriptPath = Join-Path $PSScriptRoot "listener.mjs"
$DataDir = if ($env:IIUM_SANCTUARY_DATA) { $env:IIUM_SANCTUARY_DATA } else { Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) "data" }
$AuthDir = Join-Path $DataDir "secrets\wa_auth"

if (-not (Test-Path $AuthDir)) {
    throw "Run setup_whatsapp.mjs first to link your WhatsApp account and choose academic groups."
}

$Action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -WindowStyle Hidden -Command `"& '$NodePath' '$ScriptPath'`""
$Trigger = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
$Settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 2)
$Principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Limited

Register-ScheduledTask -TaskName $TaskName -Action $Action -Trigger $Trigger -Settings $Settings -Principal $Principal -Force | Out-Null
Start-ScheduledTask -TaskName $TaskName
Write-Host "Installed and started '$TaskName' (runs hidden at login)."
