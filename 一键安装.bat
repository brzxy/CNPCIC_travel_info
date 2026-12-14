@echo off
setlocal enabledelayedexpansion
title CNPCIC Travel Assistant - Installer
echo ============================================================
echo   CNPCIC Travel Assistant - One-File Installer
echo ============================================================
echo This single file downloads the app from GitHub, then sets up
echo Python and a desktop shortcut. Internet is needed once for
echo the download; Python setup may also need internet.
echo.
set "INSTALL=%USERPROFILE%\CNPCIC Travel"
echo Install folder: !INSTALL!
echo.

echo [..] Downloading app files from GitHub...
set "SOURCE_DIR=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -EncodedCommand JABFAHIAcgBvAHIAQQBjAHQAaQBvAG4AUAByAGUAZgBlAHIAZQBuAGMAZQA9ACcAUwB0AG8AcAAnAAoAdAByAHkAIAB7ACAAWwBOAGUAdAAuAFMAZQByAHYAaQBjAGUAUABvAGkAbgB0AE0AYQBuAGEAZwBlAHIAXQA6ADoAUwBlAGMAdQByAGkAdAB5AFAAcgBvAHQAbwBjAG8AbAA9AFsATgBlAHQALgBTAGUAYwB1AHIAaQB0AHkAUAByAG8AdABvAGMAbwBsAFQAeQBwAGUAXQA6ADoAVABsAHMAMQAyACAAfQAgAGMAYQB0AGMAaAAgAHsAfQAKACQAbwB3AG4AZQByAD0AJwBiAHIAegB4AHkAJwA7ACAAJAByAGUAcABvAD0AJwBDAE4AUABDAEkAQwBfAHQAcgBhAHYAZQBsAF8AaQBuAGYAbwAnAAoAJABkAGUAcwB0AD0ASgBvAGkAbgAtAFAAYQB0AGgAIAAkAGUAbgB2ADoAVQBTAEUAUgBQAFIATwBGAEkATABFACAAJwBDAE4AUABDAEkAQwAgAFQAcgBhAHYAZQBsACcACgBOAGUAdwAtAEkAdABlAG0AIAAtAEkAdABlAG0AVAB5AHAAZQAgAEQAaQByAGUAYwB0AG8AcgB5ACAALQBGAG8AcgBjAGUAIAAtAFAAYQB0AGgAIAAkAGQAZQBzAHQAIAB8ACAATwB1AHQALQBOAHUAbABsAAoAJABoAD0AQAB7ACcAVQBzAGUAcgAtAEEAZwBlAG4AdAAnAD0AJwBDAE4AUABDAEkAQwAtAEkAbgBzAHQAYQBsAGwAZQByACcAOwAnAEEAYwBjAGUAcAB0ACcAPQAnAGEAcABwAGwAaQBjAGEAdABpAG8AbgAvAHYAbgBkAC4AZwBpAHQAaAB1AGIAKwBqAHMAbwBuACcAfQAKACQAdwBhAG4AdAA9AEAAKAAnAPpRTIgfkMiJLgBwAHkAdwAnACwAJwB/Tyh19IsOZi4AdAB4AHQAJwAsACcAcGVuYy8AZQB4AHAAbwByAHQAXwBkAG8AbgBlAF8AbgBvAHQAZQBzAC4AcAB5ACcALAAnAHBlbmMvAPxb+lHyXYxbEGL7TqFSLgBiAGEAdAAnACkACgBmAG8AcgBlAGEAYwBoACgAJAB3ACAAaQBuACAAJAB3AGEAbgB0ACkAewAKACAAIAAkAHMAZQBnAD0AQAAoACQAdwAgAC0AcwBwAGwAaQB0ACAAJwAvACcAKQAKACAAIAAkAGEAcABpAD0AJwBoAHQAdABwAHMAOgAvAC8AYQBwAGkALgBnAGkAdABoAHUAYgAuAGMAbwBtAC8AcgBlAHAAbwBzAC8AJwArACQAbwB3AG4AZQByACsAJwAvACcAKwAkAHIAZQBwAG8AKwAnAC8AYwBvAG4AdABlAG4AdABzAC8AJwAKACAAIAAkAGEAcABpACsAPQAgACgAKAAkAHMAZQBnACAAfAAgAEYAbwByAEUAYQBjAGgALQBPAGIAagBlAGMAdAAgAHsAIABbAHUAcgBpAF0AOgA6AEUAcwBjAGEAcABlAEQAYQB0AGEAUwB0AHIAaQBuAGcAKAAkAF8AKQAgAH0AKQAgAC0AagBvAGkAbgAgACcALwAnACkACgAgACAAJABqAD0ASQBuAHYAbwBrAGUALQBSAGUAcwB0AE0AZQB0AGgAbwBkACAALQBVAHIAaQAgACQAYQBwAGkAIAAtAEgAZQBhAGQAZQByAHMAIAAkAGgAIAAtAFQAaQBtAGUAbwB1AHQAUwBlAGMAIAAzADAACgAgACAAJABiAD0AWwBDAG8AbgB2AGUAcgB0AF0AOgA6AEYAcgBvAG0AQgBhAHMAZQA2ADQAUwB0AHIAaQBuAGcAKAAoACQAagAuAGMAbwBuAHQAZQBuAHQAIAAtAHIAZQBwAGwAYQBjAGUAIAAnAFwAcwAnACwAJwAnACkAKQAKACAAIABpAGYAKAAkAHcAIAAtAGUAcQAgACcA+lFMiB+QyIkuAHAAeQB3ACcAIAAtAGEAbgBkACAAJABiAC4ATABlAG4AZwB0AGgAIAAtAGwAdAAgADEAMAAwADAAMAAwACkAewAgAHQAaAByAG8AdwAgACcAZABvAHcAbgBsAG8AYQBkAGUAZAAgAHMAYwByAGkAcAB0ACAAaQBzACAAdABvAG8AIABzAG0AYQBsAGwAJwAgAH0ACgAgACAAJABvAHUAdAA9AEoAbwBpAG4ALQBQAGEAdABoACAAJABkAGUAcwB0ACAAKAAoACQAcwBlAGcAKQAgAC0AagBvAGkAbgAgACcAXAAnACkACgAgACAATgBlAHcALQBJAHQAZQBtACAALQBJAHQAZQBtAFQAeQBwAGUAIABEAGkAcgBlAGMAdABvAHIAeQAgAC0ARgBvAHIAYwBlACAALQBQAGEAdABoACAAKABTAHAAbABpAHQALQBQAGEAdABoACAALQBQAGEAcgBlAG4AdAAgACQAbwB1AHQAKQAgAHwAIABPAHUAdAAtAE4AdQBsAGwACgAgACAAWwBJAE8ALgBGAGkAbABlAF0AOgA6AFcAcgBpAHQAZQBBAGwAbABCAHkAdABlAHMAKAAkAG8AdQB0ACwAJABiACkACgAgACAAVwByAGkAdABlAC0ATwB1AHQAcAB1AHQAIAAoACcAWwBPAEsAXQAgACcAKwAkAHcAKQAKAH0ACgAkAHMAcgBjAD0AJABlAG4AdgA6AFMATwBVAFIAQwBFAF8ARABJAFIACgBpAGYAKAAkAHMAcgBjACAALQBhAG4AZAAgACgAVABlAHMAdAAtAFAAYQB0AGgAIAAoAEoAbwBpAG4ALQBQAGEAdABoACAAJABzAHIAYwAgACcAcGVuYycAKQApACkAewAKACAAIAAkAHMAZABpAHIAPQBKAG8AaQBuAC0AUABhAHQAaAAgACQAcwByAGMAIAAnAHBlbmMnAAoAIAAgACQAZABkAGkAcgA9AEoAbwBpAG4ALQBQAGEAdABoACAAJABkAGUAcwB0ACAAJwBwZW5jJwAKACAAIABOAGUAdwAtAEkAdABlAG0AIAAtAEkAdABlAG0AVAB5AHAAZQAgAEQAaQByAGUAYwB0AG8AcgB5ACAALQBGAG8AcgBjAGUAIAAtAFAAYQB0AGgAIAAkAGQAZABpAHIAIAB8ACAATwB1AHQALQBOAHUAbABsAAoAIAAgAEcAZQB0AC0AQwBoAGkAbABkAEkAdABlAG0AIAAtAEwAaQB0AGUAcgBhAGwAUABhAHQAaAAgACQAcwBkAGkAcgAgAC0ARgBpAGwAdABlAHIAIAAnACoALgBqAHMAbwBuACcAIAAtAEYAaQBsAGUAIAB8ACAARgBvAHIARQBhAGMAaAAtAE8AYgBqAGUAYwB0ACAAewAKACAAIAAgACAAJABvAHUAdAA9AEoAbwBpAG4ALQBQAGEAdABoACAAJABkAGQAaQByACAAJABfAC4ATgBhAG0AZQAKACAAIAAgACAAaQBmACgALQBuAG8AdAAgACgAVABlAHMAdAAtAFAAYQB0AGgAIAAkAG8AdQB0ACkAKQB7AAoAIAAgACAAIAAgACAAQwBvAHAAeQAtAEkAdABlAG0AIAAtAEwAaQB0AGUAcgBhAGwAUABhAHQAaAAgACQAXwAuAEYAdQBsAGwATgBhAG0AZQAgAC0ARABlAHMAdABpAG4AYQB0AGkAbwBuACAAJABvAHUAdAAKACAAIAAgACAAIAAgAFcAcgBpAHQAZQAtAE8AdQB0AHAAdQB0ACAAKAAnAFsATwBLAF0AIABtAGkAZwByAGEAdABlAGQAIAAnACsAJABfAC4ATgBhAG0AZQApAAoAIAAgACAAIAB9AAoAIAAgAH0ACgB9AAoAVwByAGkAdABlAC0ATwB1AHQAcAB1AHQAIAAoACcAWwBPAEsAXQAgAEkAbgBzAHQAYQBsAGwAZQBkACAAdABvACAAJwArACQAZABlAHMAdAApAAoA

if errorlevel 1 goto :dl_failed
echo [OK] App files downloaded.
echo.

cd /d "%INSTALL%"
if not exist "*.pyw" goto :dl_failed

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

:dl_failed
echo [X] Download failed. Check your internet, or get the full package:
echo     https://github.com/brzxy/CNPCIC_travel_info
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

rem ---- optional desktop shortcut ----
set "ASK="
set /p "ASK=Create desktop shortcut? (Y/N): "
if /i not "!ASK!"=="Y" goto :skipsc
for %%f in (*.pyw) do set "APP=%%~dpf%%f"
powershell -NoProfile -Command "$ws=New-Object -ComObject WScript.Shell; $desktop=$ws.SpecialFolders('Desktop'); if(-not $desktop){$desktop=[Environment]::GetFolderPath('UserProfile')+'\Desktop'}; $sc=$ws.CreateShortcut($desktop+'\CNPCIC Travel.lnk'); $sc.TargetPath='%PYEXE%'; $sc.Arguments='%APP%'; $sc.WorkingDirectory='%CD%'; $sc.Description='CNPCIC Travel Assistant'; $sc.Save()"
echo [OK] Desktop shortcut created
:skipsc
echo.

set "RUN="
set /p "RUN=Launch the app now? (Y/N): "
if /i "!RUN!"=="Y" start "" "%PYEXE%" "%APP%"

echo.
echo Done. Double-click start_app.bat any time to open the app.
echo Install folder: %INSTALL%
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
