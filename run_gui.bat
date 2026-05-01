@echo off
cd /d "%~dp0"
set "TARGET=%~dp0launch_gui.pyw"
set "PYTHONW="

where pythonw >nul 2>nul
if not errorlevel 1 set "PYTHONW=pythonw"

if not defined PYTHONW if exist "%USERPROFILE%\anaconda3\pythonw.exe" set "PYTHONW=%USERPROFILE%\anaconda3\pythonw.exe"
if not defined PYTHONW if exist "%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe" set "PYTHONW=%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe"
if not defined PYTHONW if exist "%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe" set "PYTHONW=%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe"
if not defined PYTHONW if exist "%LOCALAPPDATA%\Programs\Python\Python311\pythonw.exe" set "PYTHONW=%LOCALAPPDATA%\Programs\Python\Python311\pythonw.exe"

if not defined PYTHONW (
  echo pythonw.exe를 찾지 못했습니다.
  echo Python 또는 Anaconda가 설치된 경로를 확인한 뒤 README의 터미널 실행 방법을 사용하세요.
  pause
  exit /b 1
)

start "" "%PYTHONW%" "%TARGET%"
