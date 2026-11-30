#!/bin/bash
cd "$(dirname "$0")"
docker compose down
echo "PDF → Word остановлен."
read -p "Нажмите Enter, чтобы закрыть…"
