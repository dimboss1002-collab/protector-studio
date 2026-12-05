#!/usr/bin/env bash
# Установка и запуск пары ботов PROTECTOR на VPS (Ubuntu/Debian).
#   avito_daemon.py  — опрос Avito Messenger, письмо лидов в Telegram
#   tg_calculator.py — Telegram-калькулятор
#
# Переменные окружения (задайте перед запуском или вставьте в .env):
#   AVITO_USER_ID, AVITO_SESSION, TELEGRAM_BOT_TOKEN, TELEGRAM_CHAT_ID,
#   TELEGRAM_CALC_TOKEN, POLL_SECONDS
set -euo pipefail

APP_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
VENV="$APP_DIR/.venv"
SERVICE_USER="${SUDO_USER:-$(whoami)}"

echo "==> Работаем в $APP_DIR"

# --- Python 3 + venv + pip ----------------------------------------------
if ! command -v python3 >/dev/null 2>&1; then
    echo "==> Ставлю python3..."
    sudo apt-get update -qq
    sudo apt-get install -y -qq python3 python3-venv python3-pip
fi

if [ ! -x "$VENV/bin/python" ]; then
    echo "==> Создаю venv..."
    python3 -m venv "$VENV"
fi

echo "==> Ставлю зависимости..."
"$VENV/bin/pip" install --upgrade pip -q
"$VENV/bin/pip" install -r "$APP_DIR/requirements.txt"

# --- systemd-юниты ------------------------------------------------------
install_unit() {
    local name="$1" cmd="$2"
    local unit="/etc/systemd/system/${name}.service"
    echo "==> Пишу unit $unit"
    sudo tee "$unit" >/dev/null <<EOF
[Unit]
Description=${name} (PROTECTOR)
After=network-online.target
Wants=network-online.target

[Service]
Type=simple
User=${SERVICE_USER}
WorkingDirectory=${APP_DIR}
ExecStart=${VENV}/bin/python ${cmd}
EnvironmentFile=${APP_DIR}/.env
Restart=always
RestartSec=5

[Install]
WantedBy=multi-user.target
EOF
    sudo systemctl daemon-reload
    sudo systemctl enable "${name}.service"
    sudo systemctl restart "${name}.service"
    echo "==> ${name}: $(sudo systemctl is-active ${name}.service)"
}

install_unit "protector-avito-daemon" "$APP_DIR/avito_daemon.py"
install_unit "protector-avito-calc"   "$APP_DIR/tg_calculator.py"

echo
echo "Готово. Статус:"
systemctl --no-pager --no-legend status protector-avito-daemon 2>/dev/null | head -3 || true
systemctl --no-pager --no-legend status protector-avito-calc 2>/dev/null | head -3 || true
echo
echo "Логи: journalctl -u protector-avito-daemon -f"
echo "Проверка прайса: $VENV/bin/python $APP_DIR/avito_daemon.py --prices"