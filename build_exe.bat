@echo off
rem Builds dist\ScheduleAnalyzer.exe (onefile, windowed).
rem Python: %SCHEDULE_ANALYZER_PYTHON% if set, else .venv\Scripts\python.exe, else python on PATH.
rem Pass --no-pause (any argument) to skip the final "press any key".
chcp 65001 > nul
setlocal
cd /d "%~dp0"

set "PY=%SCHEDULE_ANALYZER_PYTHON%"
if not defined PY if exist ".venv\Scripts\python.exe" set "PY=.venv\Scripts\python.exe"
if not defined PY set "PY=python"

echo ========================================
echo Створення EXE файлу...
echo Python: %PY%
echo ========================================

"%PY%" -c "import PySide6, PyInstaller, PIL, icalendar, pytz" > nul 2>&1
if errorlevel 1 (
    echo ПОМИЛКА: у "%PY%" немає потрібних пакетів. Встановіть: pip install -r requirements.txt
    goto :fail
)

"%PY%" -X utf8 -m PyInstaller --noconfirm --clean --onefile --windowed --name ScheduleAnalyzer ^
    --collect-data pytz --collect-data icalendar --hidden-import icalendar --hidden-import pytz ^
    --exclude-module tkinter ^
    --icon assets\app.ico --add-data "assets\app.ico;assets" ^
    main.py
if errorlevel 1 (
    echo ПОМИЛКА: PyInstaller завершився з помилкою.
    goto :fail
)

if not exist "dist\ScheduleAnalyzer.exe" (
    echo ПОМИЛКА: dist\ScheduleAnalyzer.exe не створено.
    goto :fail
)

echo.
echo ========================================
echo Готово! EXE файл: dist\ScheduleAnalyzer.exe
echo ========================================
if "%~1"=="" pause
exit /b 0

:fail
if "%~1"=="" pause
exit /b 1
