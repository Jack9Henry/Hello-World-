@echo off
rem Creates a weekly Task Scheduler job (Sunday 10:00) that runs run_sync.bat.
rem Change /D SUN or /ST 10:00 below if you want another day or time.
schtasks /Create /F /TN "Telenet mail sync" /SC WEEKLY /D SUN /ST 10:00 /TR "\"%~dp0run_sync.bat\""
echo.
echo Check it in Task Scheduler under "Telenet mail sync".
pause
