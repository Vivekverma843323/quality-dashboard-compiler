@echo off
:: Creates a Windows Task Scheduler job that runs the dashboard every day at 08:00 AM.
:: Run this file ONCE as Administrator.

schtasks /create ^
  /tn "DailyQualityDashboard" ^
  /tr "C:\QualityDashboard\run_dashboard.bat" ^
  /sc DAILY ^
  /st 08:00 ^
  /ru "%USERNAME%" ^
  /rl HIGHEST ^
  /f

if %ERRORLEVEL% EQU 0 (
    echo.
    echo  Task created successfully.
    echo  It will run every day at 08:00 AM under your Windows account.
    echo  To change the time: schtasks /change /tn "DailyQualityDashboard" /st HH:MM
    echo  To delete:          schtasks /delete /tn "DailyQualityDashboard" /f
    echo  To run now:         schtasks /run    /tn "DailyQualityDashboard"
) else (
    echo.
    echo  ERROR: Could not create task. Make sure you right-clicked and chose
    echo  "Run as Administrator" before opening this file.
)
pause
