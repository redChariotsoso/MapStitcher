@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist MapStitcher.exe (
  echo MapStitcher.exe not found, compiling...
  call build.bat
)
start "" MapStitcher.exe
