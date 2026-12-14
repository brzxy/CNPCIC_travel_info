@echo off
setlocal
set "PYW="
where pythonw >nul 2>&1 && set "PYW=pythonw"
if not defined PYW (
  for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do (
    if exist "%%D\pythonw.exe" set "PYW=%%D\pythonw.exe"
  )
)
if not defined PYW (
  if exist "%~dp0python\pythonw.exe" set "PYW=%~dp0python\pythonw.exe"
)
if not defined PYW (
  echo Pythonw not found. Please run yi jian an zhuang.bat first.
  pause
  exit /b 1
)
for %%f in ("%~dp0*.pyw") do start "" "%PYW%" "%%~f"
