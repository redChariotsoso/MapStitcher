@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Compiling MapStitcher...
set CSC=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" set CSC=C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe
"%CSC%" /target:winexe /optimize+ /nologo /r:System.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /out:MapStitcher.exe MapStitcher.cs
if errorlevel 1 (
  echo.
  echo [FAILED] Compilation error above.
  pause
  exit /b 1
)
echo.
echo [OK] MapStitcher.exe built.
echo.
