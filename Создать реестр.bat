@echo off
chcp 65001 >nul
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (
    py -3 "create_registry.py"
) else (
    python "create_registry.py"
)
if errorlevel 1 echo.
if errorlevel 1 echo Не удалось создать реестр. Проверьте сообщение выше.
pause
