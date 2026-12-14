@echo off
cd /d "%~dp0"
py -3 "export_done_notes.py" %* 2>nul
if not errorlevel 1 goto :done
python "export_done_notes.py" %*
if errorlevel 1 echo Python not found. Please install Python 3.
:done
echo.
pause
