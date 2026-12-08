@echo off
cd /d "%~dp0"
setlocal enabledelayedexpansion

echo ============================================================
echo   CNPCIC Travel Assistant - Installer  (ASCII build)
echo ============================================================
echo This tool needs Python 3 with tkinter, which is bundled.
echo It uses NO third-party packages, except one optional add-on:
echo pywin32, used only to read the travel table from Outlook public
echo folders. If it is not available, that auto-fetch is simply skipped
echo and you can keep dropping the Excel file in by hand.
echo The installer will check Python, then create a launcher. If Python
echo is missing it can download and install Python 3.12 with tcl/tk
echo when you are online.
echo See the included notes file for the Chinese usage guide.
echo.

set "PYEXE="
call :detect
if defined PYEXE goto :found

echo [X] Python 3 with tkinter was not found.
set "AUTOINSTALL=N"
set /p "AUTOINSTALL=Download and install Python 3.12 now? (Y/N): "
if /i not "!AUTOINSTALL!"=="Y" goto :manual

echo [..] Downloading Python 3.12 installer, about 25MB...
set "ARCH=amd64"
if /i not "%PROCESSOR_ARCHITECTURE%"=="AMD64" set "ARCH=win32"
if /i "%ARCH%"=="amd64" (
  set "PKG=python-3.12.10-amd64.exe"
  set "URL=https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe"
) else (
  set "PKG=python-3.12.10.exe"
  set "URL=https://www.python.org/ftp/python/3.12.10/python-3.12.10.exe"
)
set "INST=%TEMP%\!PKG!"

where curl >nul 2>nul
if errorlevel 1 goto :psdownload
echo      using curl...
curl -L -o "!INST!" "!URL!"
goto :afterdl

:psdownload
echo      using system download tool...
certutil -urlcache -f "!URL!" "!INST!" >nul 2>nul

:afterdl
if not exist "!INST!" goto :manual

echo [..] Installing Python silently with tcl/tk. Please wait about 1 minute...
"!INST!" /quiet PrependPath=1 InstallAllUsers=0 Include_tcltk=1 Include_pip=1 Include_test=0 Include_doc=0 Include_launcher=1
del "!INST!" >nul 2>nul

echo [..] Re-checking Python...
set "PYEXE="
call :detect
if defined PYEXE goto :found

:manual
echo [X] Automatic install failed. Please install Python 3 manually:
echo     1) Open https://www.python.org/downloads/
echo     2) Run the installer; tick: Add Python to PATH, and tcl/tk and IDLE
echo     3) Re-run this installer afterwards.
echo.
pause
exit /b 1

:found
echo [OK] Python found: %PYEXE%
echo.

rem ---- optional add-on: pywin32 (needed only for Outlook auto-fetch) ----
for %%i in ("%PYEXE%") do set "PYDIR=%%~dpi"
set "PYCONSOLE=%PYDIR%python.exe"
if not exist "%PYCONSOLE%" set "PYCONSOLE=%PYEXE%"
"%PYCONSOLE%" -c "import win32com.client" >nul 2>nul
if not errorlevel 1 goto :pywinok
echo [..] Installing optional add-on pywin32 for Outlook auto-fetch...
"%PYCONSOLE%" -m pip install --quiet --disable-pip-version-check pywin32 >nul 2>nul
"%PYCONSOLE%" -c "import win32com.client" >nul 2>nul
if errorlevel 1 (
  echo [!] pywin32 could not be installed - offline or no permission.
  echo     Outlook auto-fetch will be skipped; manual file drop still works.
) else (
  echo [OK] pywin32 ready - Outlook auto-fetch enabled.
)
goto :afterpywin
:pywinok
echo [OK] pywin32 already present - Outlook auto-fetch enabled.
:afterpywin
echo.

rem ---- create launcher (ASCII, wildcard so the Chinese .pyw name is never typed) ----
echo @echo off> "start_app.bat"
echo for %%%%f in (*.pyw) do start "" "%PYEXE%" "%%%%~dpf%%%%f">> "start_app.bat"
echo [OK] Launcher created: start_app.bat
echo.

rem ---- optional desktop shortcut (Chinese path passed as a variable, UTF-16 safe) ----
set "ASK="
set /p "ASK=Create desktop shortcut? (Y/N): "
if /i not "!ASK!"=="Y" goto :skipsc
for %%f in (*.pyw) do set "APP=%%~dpf%%f"
powershell -NoProfile -Command "$ws=New-Object -ComObject WScript.Shell; $desktop=$ws.SpecialFolders('Desktop'); if(-not $desktop){$desktop=[Environment]::GetFolderPath('UserProfile')+'\Desktop'}; $sc=$ws.CreateShortcut($desktop+'\CNPCIC Travel.lnk'); $sc.TargetPath='%PYEXE%'; $sc.Arguments='%APP%'; $sc.WorkingDirectory='%~dp0'; $sc.Description='CNPCIC Travel Assistant'; $sc.Save()"
echo [OK] Desktop shortcut created
:skipsc
echo.

set "RUN="
set /p "RUN=Launch the app now? (Y/N): "
if /i "!RUN!"=="Y" start "" "%PYEXE%" "%APP%"

echo.
echo Done. Double-click start_app.bat any time to open the app.
echo.
pause
exit /b 0

:detect
set "PYEXE="
py -3 -c "import tkinter" >nul 2>nul
if not errorlevel 1 (
  for /f "delims=" %%i in ('py -3 -c "import sys;print(sys.executable)"') do (
    if exist "%%~dpipythonw.exe" ( set "PYEXE=%%~dpipythonw.exe" ) else ( set "PYEXE=%%i" )
  )
  if defined PYEXE exit /b
)
python -c "import tkinter" >nul 2>nul
if not errorlevel 1 (
  for /f "delims=" %%i in ('python -c "import sys;print(sys.executable)"') do (
    if exist "%%~dpipythonw.exe" ( set "PYEXE=%%~dpipythonw.exe" ) else ( set "PYEXE=%%i" )
  )
  if defined PYEXE exit /b
)
for /d %%d in ("%LOCALAPPDATA%\Programs\Python\Python3*") do (
  if exist "%%d\pythonw.exe" (
    "%%d\python.exe" -c "import tkinter" >nul 2>nul
    if not errorlevel 1 ( set "PYEXE=%%d\pythonw.exe" & exit /b )
  )
)
for /d %%d in ("C:\Python3*") do (
  if exist "%%d\pythonw.exe" (
    "%%d\python.exe" -c "import tkinter" >nul 2>nul
    if not errorlevel 1 ( set "PYEXE=%%d\pythonw.exe" & exit /b )
  )
)
exit /b
