@echo off
start "iPhone DCIM Import" "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -STA -NoExit -ExecutionPolicy Bypass -File "%~dp0iosphotosync.ps1" import
