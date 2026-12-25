@echo off
rem Starts Meeting Workbook ^& Watchtower Builder. You can also drag a saved .htm page onto this file.
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0Meeting Workbook and Watchtower Builder.ps1" %*
