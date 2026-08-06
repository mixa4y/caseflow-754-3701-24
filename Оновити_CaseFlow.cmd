@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0update_caseflow.ps1" -TargetPath "%~dp0"
