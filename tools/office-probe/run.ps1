# Runs a probe script in the signed-in user's desktop on the test VM and prints what it wrote. Office's COM objects
# need that desktop: from an ssh session Excel refuses to open a workbook. The probe runs as a scheduled task of the
# user who is logged on (no password, no SYSTEM service), which is removed again when it ends.
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\vo\probe-run.ps1 -Script C:\vo\probe.ps1 [-Timeout 150]
param([Parameter(Mandatory = $true)][string]$Script, [int]$Timeout = 150)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$name = 'VibeOffice Office probe (temporary)'
$out = [IO.Path]::ChangeExtension($Script, '.out')
if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force }
$user = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$run = '/c powershell.exe -NoProfile -ExecutionPolicy Bypass -File "{0}" > "{1}" 2>&1' -f $Script, $out
$action = New-ScheduledTaskAction -Execute 'cmd.exe' -Argument $run -WorkingDirectory (Split-Path -Parent $Script)
$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
$settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit ([TimeSpan]::FromSeconds($Timeout + 30)) -MultipleInstances IgnoreNew -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
Register-ScheduledTask -TaskName $name -Action $action -Principal $principal -Settings $settings -Force | Out-Null
try {
  Start-ScheduledTask -TaskName $name
  $until = (Get-Date).AddSeconds($Timeout)
  Start-Sleep -Seconds 2
  while ((Get-ScheduledTask -TaskName $name).State -eq 'Running' -and (Get-Date) -lt $until) { Start-Sleep -Seconds 1 }
  if ((Get-ScheduledTask -TaskName $name).State -eq 'Running') { Stop-ScheduledTask -TaskName $name; Write-Output 'PROBE TIMED OUT' }
} finally {
  Unregister-ScheduledTask -TaskName $name -Confirm:$false
}
if (Test-Path -LiteralPath $out) { Get-Content -LiteralPath $out -Encoding Default } else { Write-Output 'PROBE WROTE NOTHING' }
