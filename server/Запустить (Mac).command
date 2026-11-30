#!/bin/bash
cd "$(dirname "$0")"
if ! docker info >/dev/null 2>&1; then
  echo "Docker не запущен. Откройте приложение Docker Desktop, подождите минуту и запустите этот файл снова."
  read -p "Нажмите Enter, чтобы закрыть…"; exit 1
fi
echo "Запускаю PDF → Word (первый раз может занять несколько минут)…"
docker compose up -d --build || { read -p "Что-то пошло не так. Нажмите Enter…"; exit 1; }
sleep 3
open "http://localhost:8000"
echo "Готово! Страница открыта в браузере: http://localhost:8000"
read -p "Нажмите Enter, чтобы закрыть это окно (сервис продолжит работать)…"
