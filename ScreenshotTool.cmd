@echo off
rem Launch the screenshot tool in a standalone process (avoids VSCode PowerShell host issues)
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0ScreenshotTool.ps1"