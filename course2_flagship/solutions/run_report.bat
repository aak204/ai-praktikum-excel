@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo === Запуск сборки еженедельного отчёта «Вектор-Снаб» ===
python run_weekly_report.py
if %ERRORLEVEL% NEQ 0 (
    echo [ОШИБКА] Сборка завершилась с кодом %ERRORLEVEL%. Проверьте текст выше.
    pause
    exit /b %ERRORLEVEL%
)
echo Готово! Отчёт лежит в папке ..\output\weekly_report_W43.xlsx
pause
