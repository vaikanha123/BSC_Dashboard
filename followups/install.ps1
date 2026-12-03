# Installs WorkHub (follow-up reminder pop-ups) for the current Windows user (no admin needed).
#  - copies followups.py to %LOCALAPPDATA%\BSCFollowups\bin
#  - creates a Windows scheduled task that checks the timers every 15 minutes
# Re-running it is safe (it overwrites its own pieces).

$ErrorActionPreference = 'Stop'
$pythonw = 'C:\Users\omkar\AppData\Local\Programs\Python\Python312\pythonw.exe'
if (-not (Test-Path $pythonw)) { throw "pythonw.exe not found at $pythonw" }

$data = Join-Path $env:LOCALAPPDATA 'BSCFollowups'
$bin  = Join-Path $data 'bin'
New-Item -ItemType Directory -Force $bin | Out-Null
Copy-Item (Join-Path $PSScriptRoot 'followups.py'), (Join-Path $PSScriptRoot 'workhub.py'), (Join-Path $PSScriptRoot 'workhub_server.py') $bin -Force
$script = Join-Path $bin 'followups.py'

# Remove the old toast-notification pieces (their buttons never worked on this laptop)
Remove-Item -Path 'HKCU:\Software\Classes\AppUserModelId\BSC.Followups' -Recurse -ErrorAction SilentlyContinue
Remove-Item -Path 'HKCU:\Software\Classes\bscfollowup' -Recurse -ErrorAction SilentlyContinue

# Old name of the Windows task (renamed to WorkHub on 2026-12-03)
Unregister-ScheduledTask -TaskName 'BSC Follow-up Pop-ups' -Confirm:$false -ErrorAction SilentlyContinue

# Timer check every 15 minutes while logged in
$action   = New-ScheduledTaskAction -Execute $pythonw -Argument "`"$script`" check" -WorkingDirectory $bin
$every15  = New-ScheduledTaskTrigger -Once -At (Get-Date).Date -RepetitionInterval (New-TimeSpan -Minutes 15)
$atLogon  = New-ScheduledTaskTrigger -AtLogOn -User "$env:USERDOMAIN\$env:USERNAME"
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
            -ExecutionTimeLimit (New-TimeSpan -Minutes 5) -MultipleInstances IgnoreNew
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName 'WorkHub' -Action $action -Trigger @($every15, $atLogon) `
    -Settings $settings -Principal $principal -Description 'Shows the follow-up reminder window when a timer runs out' -Force | Out-Null

Write-Output "Installed. Data folder: $data"
