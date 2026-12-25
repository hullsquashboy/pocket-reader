@echo off
rem Starts Pocket Bible ^& Meeting Builder.
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0Pocket Bible and Meeting Builder.ps1" %*
