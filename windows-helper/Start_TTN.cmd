@echo off
setlocal
cd /d "%~dp0"
set "CSC=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" set "CSC=%SystemRoot%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if not exist "%CSC%" (
  echo .NET Framework 4.x compiler not found. Contact IT support.
  pause
  exit /b 1
)
if not exist "%~dp0TTNHelper.cs" (
  echo Extract ALL files from the ZIP before starting.
  pause
  exit /b 1
)
set "BIN=%LOCALAPPDATA%\TTN-Helper\bin"
if not exist "%BIN%" mkdir "%BIN%"
if not exist "%BIN%" (
  echo Cannot create a local helper directory.
  pause
  exit /b 1
)
"%CSC%" /nologo /codepage:65001 /target:winexe /optimize+ /reference:System.dll,System.Core.dll,System.Drawing.dll,System.Windows.Forms.dll /out:"%BIN%\TTNHelper.exe" "%~dp0TTNHelper.cs"
if errorlevel 1 (
  echo Cannot start the helper. Send the error to the developer.
  pause
  exit /b 1
)
start "" "%BIN%\TTNHelper.exe"
endlocal
