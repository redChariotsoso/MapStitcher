@echo off
rem Build MapStitcher. Output exe name carries the version read from MapStitcher.cs (AppVersion).
cd /d "%~dp0"
set VER=
for /f "tokens=2 delims==" %%a in ('findstr /c:"public const string AppVersion" MapStitcher.cs') do set VER=%%a
set VER=%VER: =%
set VER=%VER:"=%
set VER=%VER:;=%
if "%VER%"=="" set VER=0.0.0.0
set OUT=MapStitcher_v%VER%.exe
echo Compiling %OUT% ...
set CSC=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" set CSC=C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe
"%CSC%" /target:winexe /optimize+ /nologo /codepage:65001 /r:System.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /out:%OUT% MapStitcher.cs
if errorlevel 1 (
  echo.
  echo [FAILED] Compilation error above.
  pause
  exit /b 1
)
rem also copy to MapStitcher.exe (run.bat / --selftest / --bench use this name, always the latest build)
copy /y "%OUT%" MapStitcher.exe >nul
echo.
echo [OK] %OUT% built.
echo.
