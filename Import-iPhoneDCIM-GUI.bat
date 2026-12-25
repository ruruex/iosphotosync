@echo off
start "iPhone DCIM Import GUI" "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "%~dp0Import-iPhoneDCIM-GUI.ps1"
