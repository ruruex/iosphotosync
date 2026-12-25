@echo off
start "iPhone NAS Backup GUI" "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "%~dp0iosphotosync.ps1" backup-gui
