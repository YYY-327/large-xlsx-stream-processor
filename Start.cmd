@echo off
cd /d "%~dp0"
set "CSC=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" exit /b 1
set "OUT=%TEMP%\LedgerStream-%RANDOM%-%RANDOM%.exe"
set "MODE=winexe"
if /i "%~1"=="test" set "MODE=exe"
"%CSC%" /nologo /codepage:65001 /optimize+ /target:%MODE% /out:"%OUT%" /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll /r:System.Web.Extensions.dll /r:System.Xml.Linq.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll Ledger.cs
if errorlevel 1 (pause & exit /b 1)
if /i "%~1"=="test" ("%OUT%" %2) else (start "" /wait "%OUT%")
set "RESULT=%ERRORLEVEL%"
del "%OUT%"
exit /b %RESULT%
