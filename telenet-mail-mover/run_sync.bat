@echo off
rem Runs the mail sync without questions. Used by Windows Task Scheduler.
cd /d "%~dp0"
if not exist logs mkdir logs
python mailmover.py sync --yes >> logs\scheduled-sync.txt 2>&1
