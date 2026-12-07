# Регистрация еженедельной задачи в Планировщике Windows (каждый понедельник в 08:30)
# Запустите PowerShell от имени текущего пользователя:
#   powershell -ExecutionPolicy Bypass -File .\schedule_task_windows.ps1

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PythonExe = (Get-Command python).Source
$ReportScript = Join-Path $ScriptDir "run_weekly_report.py"

$Action = New-ScheduledTaskAction -Execute $PythonExe -Argument "`"$ReportScript`"" -WorkingDirectory $ScriptDir
$Trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday -At 08:30

Register-ScheduledTask `
    -TaskName "VektorSnab_Weekly_Excel_Report" `
    -Action $Action `
    -Trigger $Trigger `
    -Description "Еженедельная сборка Excel-отчёта по 12 филиалам (Курс ИИ-практикум)" `
    -Force

Write-Host "Задача VektorSnab_Weekly_Excel_Report создана (понедельник, 08:30)."
