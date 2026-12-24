@echo off
setlocal
rem Build a standalone exe folder with Nuitka.
rem Run on a Windows PC with internet access and uv (uv downloads Python 3.10 if needed).
rem Usage: build.bat [script name without .py]   (default: main, so double-click works)
cd /d "%~dp0"
set "SCRIPT=%~1"
if "%SCRIPT%"=="" set "SCRIPT=main"
if not exist "%SCRIPT%.py" (
  echo %SCRIPT%.py not found.
  goto :error
)
rem OUT: name of the exe and its folder (main is built as case_export).
set "OUT=%SCRIPT%"
if /i "%SCRIPT%"=="main" set "OUT=case_export"
echo Building %SCRIPT%.py
where uv >nul 2>nul
if errorlevel 1 (
  echo ERROR: uv was not found. Install uv and run this again.
  goto :error
)
rem Call the build venv's python directly instead of "uv run" (keeps .venv and pyproject untouched).
set "VENV=.venv-build"
set "PY=%VENV%\Scripts\python.exe"

if not exist "%PY%" (
  echo [1/4] Creating %VENV% with Python 3.10 ...
  uv venv --python 3.10 "%VENV%" || goto :error
) else (
  echo [1/4] Using existing %VENV%
)

echo [2/4] Installing build tools ...
uv pip install --python "%PY%" Nuitka==4.0 pywinauto==0.6.9 pywin32==306 comtypes==1.4.16 || goto :error

rem pywinauto generates comtypes.gen.UIAutomationClient at first use; generate it now so it is bundled.
echo [3/4] Generating UI Automation wrappers ...
"%PY%" -c "import comtypes.client; comtypes.client.GetModule('UIAutomationCore.dll'); import pywinauto.uia_defines" || goto :error

rem main is a window app (tkinter): no console window. Other scripts (inspect_ui) keep the console.
set "GUI_OPTS=--windows-console-mode=force"
if /i "%SCRIPT%"=="main" set "GUI_OPTS=--windows-console-mode=disable --enable-plugin=tk-inter"
rem The icon is used twice: embedded in the exe, and in the icon folder for the window (main.py).
if /i "%SCRIPT%"=="main" set "GUI_OPTS=%GUI_OPTS% --windows-icon-from-ico=case_export.ico --include-data-files=case_export.ico=icon/case_export.ico"
if /i "%SCRIPT%"=="main" (
  "%PY%" -c "import tkinter; tkinter.Tcl()" || (
    echo ERROR: tkinter is not available in %VENV%. Delete %VENV% and run this again.
    goto :error
  )
)

echo [4/4] Building with Nuitka (the first run may take 10+ minutes) ...
rem Nuitka may fail with "getWindowsShortPathName" if the work folder does not exist yet.
if not exist "dist\%OUT%.build" mkdir "dist\%OUT%.build"
"%PY%" -m nuitka --standalone %GUI_OPTS% --assume-yes-for-downloads --remove-output --output-dir=dist --output-folder-name=%OUT% --output-filename=%OUT%.exe --include-package=comtypes --include-package=pywinauto "%SCRIPT%.py" || goto :error
rem main_settings.bat starts case_export.exe with --settings (use settings.json); put it next to case_export.exe.
if /i "%SCRIPT%"=="main" copy /y "main_settings.bat" "dist\case_export.dist\" >nul || goto :error

echo.
echo Done: dist\%OUT%.dist\%OUT%.exe
echo       (copy the whole dist\%OUT%.dist folder to the target PC)
pause
exit /b 0

:error
echo.
echo Build failed.
pause
exit /b 1
