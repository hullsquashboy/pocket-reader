@echo off
rem Starts Pocket Bible Reader Builder. You can also drag .ixl or .htm files onto this file.
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0Pocket Bible Reader Builder.ps1" %*
