@echo off
chcp 65001 > nul
rem Usage: scripts\run_tests.bat [offline^|protect^|stage1^|stage2^|rules^|all]
rem   offline : no Excel needed (form detection + base protection on the real sample files)
rem   protect : offline + the same checks through Excel
rem   all     : every suite (needs Excel)

set FW=C:\Windows\Microsoft.NET\Framework64\v4.0.30319
set OUT=test_temp\TestRunner.exe
if not exist test_temp mkdir test_temp

"%FW%\csc.exe" -nologo /target:exe /resource:rocket_hd.png,MergeBooster.rocket_hd.png /out:%OUT% /main:ExcelDiffAggregator.Tests.TestRunner /r:System.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Microsoft.CSharp.dll /r:System.Core.dll /r:System.Xml.dll /r:"%FW%\System.IO.Compression.dll" /r:"%FW%\System.IO.Compression.FileSystem.dll" src\cs\*.cs tests\*.cs
if %ERRORLEVEL% neq 0 exit /b %ERRORLEVEL%

set SUITE=%1
if "%SUITE%"=="" set SUITE=offline
%OUT% %SUITE%
