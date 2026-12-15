# 매일 정해진 시각에 run_daily.bat 를 실행하도록 Windows 작업 스케줄러에 등록한다.
# 사용: PowerShell 에서  .\register_schedule.ps1            (기본 07:30)
#       .\register_schedule.ps1 -At "08:00"
# 해제: Unregister-ScheduledTask -TaskName "FaultLog_Daily_Update" -Confirm:$false
param([string]$At = "07:30")

$bat = Join-Path $PSScriptRoot "run_daily.bat"
$action = New-ScheduledTaskAction -Execute $bat -Argument "auto" -WorkingDirectory $PSScriptRoot
$trigger = New-ScheduledTaskTrigger -Daily -At $At
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable
Register-ScheduledTask -TaskName "FaultLog_Daily_Update" -Action $action -Trigger $trigger -Settings $settings `
    -Description "작업일지를 읽어 연도별/총 취합 고장일지를 다시 만든다" -Force
Write-Host "등록 완료: 매일 $At 에 $bat 실행"
