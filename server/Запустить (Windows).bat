@echo off
chcp 65001 >nul
cd /d "%~dp0"
docker info >nul 2>&1
if errorlevel 1 (
  echo Docker не запущен. Откройте Docker Desktop, подождите минуту и запустите этот файл снова.
  pause
  exit /b 1
)
echo Запускаю PDF -^> Word (первый раз может занять несколько минут)...
docker compose up -d --build
if errorlevel 1 ( pause & exit /b 1 )
timeout /t 3 >nul
start http://localhost:8000
echo Готово! Страница открыта в браузере: http://localhost:8000
pause
