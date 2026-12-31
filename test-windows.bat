@echo off
rem test-windows.bat - double-click to run every test on a Windows PC.
rem
rem Needs nothing but Windows. Works on a temporary copy, so this folder stays
rem untouched apart from the report: test-results-windows.txt.
rem
rem Small windows open and close by themselves during the "ui" suite, and "http"
rem uses the network. Office tests are off: set JSW_TEST_OFFICE=1 to enable them.
rem
rem This file must keep CRLF line endings (see .gitattributes): cmd.exe can miss
rem labels in a file with LF endings.

setlocal enableextensions disabledelayedexpansion
title jscriptowork tests
set "CI="
set "REPORT=%~dp0test-results-windows.txt"
set "WORK=%TEMP%\jsw-test-%RANDOM%%RANDOM%"
set /a OK=0, BAD=0

if not exist "%~dp0bin\tests\test-core.js" goto notextracted

2>nul >"%REPORT%" echo jscriptowork test report
if not exist "%REPORT%" set "REPORT=%TEMP%\test-results-windows.txt"
>"%REPORT%" echo jscriptowork test report
>>"%REPORT%" echo %DATE% %TIME%
ver >>"%REPORT%"

echo.
echo  Preparing a temporary copy...
mkdir "%WORK%" 2>nul
for %%d in (bin libs dist examples) do xcopy "%~dp0%%d" "%WORK%\p\%%d" /E /I /Q /Y >nul
copy /y "%~dp0build.js" "%WORK%\p\" >nul
if not exist "%WORK%\p\build.js" goto nocopy
if not exist "%WORK%\p\examples\hello-world.js" goto nocopy
mkdir "%WORK%\logs"
cd /d "%WORK%\p"

>"%WORK%\engine.js" echo WScript.Echo("JScript " + ScriptEngineMajorVersion() + "." + ScriptEngineMinorVersion() + "." + ScriptEngineBuildVersion());
cscript.exe //nologo "%WORK%\engine.js" >>"%REPORT%" 2>&1
>>"%REPORT%" echo.

echo  Running the tests. This takes a few minutes; small windows may flash.
echo.

rem Minified first: test-build deletes and recreates dist.
if not exist "dist\launcher.min.js" goto nomin
for %%t in (core polyfills csv crypto) do call :suite min-%%t dist\launcher.min.js %%t
goto suites
:nomin
call :say "  --    minified library not tested: dist\launcher.min.js is missing"

:suites
for %%f in (bin\tests\test-*.js) do call :named "%%~nf"
for %%e in (csv-report system-info json-encode-decode base64-encode-decode) do call :example %%e run
for %%e in (hello-world progress-window qr-code-generator share-folder) do call :example %%e compile

echo.
>>"%REPORT%" echo.
if %BAD%==0 call :say "  ALL GOOD: %OK% checks passed."
if not %BAD%==0 call :say "  PROBLEMS: %BAD% failed, %OK% passed."

>>"%REPORT%" echo.
>>"%REPORT%" echo ==================== full output ====================
cd /d "%WORK%\logs"
for %%q in (*.log) do call :append "%%~nq"

cd /d "%TEMP%"
rmdir /s /q "%WORK%"
echo.
echo  Report: "%REPORT%"
echo.
pause
if %BAD%==0 exit /b 0
exit /b 1

:notextracted
echo.
echo  The project files are missing. Extract the whole zip first, then run this
echo  file from the extracted folder.
echo.
pause
exit /b 2

:nocopy
echo.
echo  Could not copy the project to "%WORK%".
echo.
pause
exit /b 2

rem --- helpers ---------------------------------------------------------------

:say
echo %~1
>>"%REPORT%" echo %~1
exit /b 0

:named
set "SUITE=%~1"
call :suite %SUITE:~5% bin\launcher.js %SUITE:~5%
exit /b 0

rem :suite <label> <launcher> <suite>
rem A missing summary is a failure whatever the exit code: cscript can return 0
rem after a script error.
:suite
set "LOG=%WORK%\logs\%~1.log"
cscript.exe //nologo "%~2" "bin\tests\test-%~3.js" >"%LOG%" 2>&1 <nul
set "CODE=%ERRORLEVEL%"
if not "%CODE%"=="0" goto failed
findstr /c:"ALL TESTS PASSED" "%LOG%" >nul
if errorlevel 1 goto failed
set /a OK+=1
call :say "  ok    %~1"
exit /b 0

:failed
set /a BAD+=1
call :say "  FAIL  %~1 (exit code %CODE%)"
findstr /b /c:"  FAIL  " /c:"  NO TESTS RAN" "%LOG%"
findstr /b /c:"  FAIL  " /c:"  NO TESTS RAN" "%LOG%" >>"%REPORT%"
exit /b 0

rem :example <name> run|compile
rem Script errors are found by "Microsoft JScript", which is in the message in
rem every Windows language.
:example
set "LOG=%WORK%\logs\example-%~1.log"
set "OUT=%WORK%\%~1.js"
cscript.exe //nologo build.js --compile "examples\%~1.js" --out "%OUT%" >"%LOG%" 2>&1 <nul
set "CODE=%ERRORLEVEL%"
if not exist "%OUT%" goto failedexample
if not "%CODE%"=="0" goto failedexample
if "%~2"=="compile" goto compiled
cscript.exe //nologo "%OUT%" >>"%LOG%" 2>&1 <nul
set "CODE=%ERRORLEVEL%"
if not "%CODE%"=="0" goto failedexample
findstr /c:"Microsoft JScript" "%LOG%" >nul
if not errorlevel 1 goto failedexample
set /a OK+=1
call :say "  ok    example %~1"
exit /b 0
:compiled
set /a OK+=1
call :say "  ok    example %~1 (compiled only, try it by hand)"
exit /b 0
:failedexample
set /a BAD+=1
call :say "  FAIL  example %~1 (exit code %CODE%), see the report"
exit /b 0

:append
>>"%REPORT%" echo.
>>"%REPORT%" echo ---------- %~1 ----------
type "%~1.log" >>"%REPORT%"
exit /b 0
