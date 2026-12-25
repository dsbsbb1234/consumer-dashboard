# 一键注册 Windows 定时任务：每天早上 09:05 自动执行数据采集与手工底稿合并
$ErrorActionPreference = "Stop"
$AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$Py = "C:\Users\Administrator\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
if (-not (Test-Path $Py)) {
    $Py = (Get-Command python).Source
}
$Script = Join-Path $AppDir "fetch_data.py"
$TaskName = "ConsumerMacroDashboardDailyFetch"

$Action = New-ScheduledTaskAction -Execute $Py -Argument "`"$Script`"" -WorkingDirectory $AppDir
$Trigger = New-ScheduledTaskTrigger -Daily -At "09:05"
$Settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable

Register-ScheduledTask -TaskName $TaskName -Action $Action -Trigger $Trigger -Settings $Settings -Force | Out-Null
Write-Host "已成功注册每日定时更新任务：$TaskName（每天 09:05 自动运行 $Script）" -ForegroundColor Green
