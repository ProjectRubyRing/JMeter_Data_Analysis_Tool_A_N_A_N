@echo off
setlocal EnableExtensions DisableDelayedExpansion

rem ============================================================================
rem  Aurora Serverless v2 (MySQL 8.4.7) A5:SQL Mk-2 Bulk CSV Export &
rem  Performance Testing Data Analysis Tool Launcher
rem  Windows 11 / PowerShell 5.1 (STA Mode)
rem ============================================================================
rem  Pass the original cmd.exe command line to PowerShell via the environment.
rem  They are not written back with %*, so %name% is not expanded a second time.
rem  Prefer AURORA_DB_PASSWORD / AURORA_SSH_PASSPHRASE so secrets are not on the
rem  process command line. &, |, <, >, ^ and quotes can still be interpreted by
rem  cmd.exe when it starts this file; those characters belong in the environment.
rem ============================================================================

set "SCRIPT_DIR=%~dp0"
set "PS1_FILE=%SCRIPT_DIR%AuroraCsvAnalyzer.ps1"

if not exist "%PS1_FILE%" (
    echo [ERROR] PowerShell script not found: "%PS1_FILE%"
    pause
    exit /b 1
)

set "PS_EXE=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PS_EXE%" (
    set "PS_EXE=powershell.exe"
)

set "_HAS_ARGS="
if not "%~1"=="" set "_HAS_ARGS=1"
if not defined _HAS_ARGS if not "%~2"=="" set "_HAS_ARGS=1"
if not defined _HAS_ARGS (
    for %%A in (%1) do set "_HAS_ARGS=1"
)

if not defined _HAS_ARGS (
    "%PS_EXE%" -NoProfile -ExecutionPolicy Bypass -STA -File "%PS1_FILE%"
    goto :after_ps
)

set "AURORA_LAUNCHER_BAT=%~f0"
set /a _FB_IDX=0
:collect_fb_loop
set "_CUR_RAW="
if not "%~1"=="" set "_CUR_RAW=1"
if not defined _CUR_RAW (
    for %%A in (%1) do set "_CUR_RAW=1"
)
if not defined _CUR_RAW if "%~2"=="" goto :run_ps_replay
set "AURORA_LAUNCHER_FB_%_FB_IDX%=%~1"
set /a _FB_IDX+=1
shift
goto :collect_fb_loop

:run_ps_replay
set "AURORA_LAUNCHER_FB_COUNT=%_FB_IDX%"
rem Read cmd's original command line even when CIM process queries are unavailable.
rem Delayed expansion here prevents the contents from being parsed as commands.
set "CMDCMDLINE="
setlocal EnableDelayedExpansion
set "AURORA_LAUNCHER_COMMAND_LINE=!CMDCMDLINE!"
setlocal DisableDelayedExpansion
"%PS_EXE%" -NoProfile -ExecutionPolicy Bypass -STA -File "%PS1_FILE%" -ReplayLauncherArgs

:after_ps
set "EXIT_CODE=%ERRORLEVEL%"
if "%EXIT_CODE%"=="130" exit /b 130
if not "%EXIT_CODE%"=="0" (
    echo.
    echo [ERROR] Execution failed with exit code %EXIT_CODE%.
    if not defined _HAS_ARGS pause
)

exit /b %EXIT_CODE%
