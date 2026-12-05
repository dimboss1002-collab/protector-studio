"""Телеграм-бот-калькулятор «PROTECTOR» (Чебоксары).

Мобильный калькулятор шиномонтажа и покраски: клиент нажимает кнопки,
выбирает услугу → диаметр диска → цвет (для покраски) — и получает цену.
Всё в одном сообщении, корректно на телефоне.

Команда /update скачивает свежий архив с GitHub и обновляет код.
Релиз: https://github.com/dimboss1002-collab/protector-avito-updates/raw/main/protector-avito.zip

Запуск:
  TELEGRAM_CALC_TOKEN=<токен> python tg_calculator.py
(или укажите token в telegram_calc_config.json)
"""
from __future__ import annotations

import json
import os
import re
import shutil
import sys
import tempfile
import time
import zipfile
from datetime import datetime
from pathlib import Path

import requests

PROJECT_DIR = Path(__file__).resolve().parent
GITHUB_UPDATE = "https://github.com/dimboss1002-collab/protector-avito-updates/raw/main/protector-avito.zip"
TELEGRAM_API = "https://api.telegram.org"

SERVICES = [
    {"k": "shinomontazh", "service": "Шиномонтаж / балансировка", "base": 800, "per": 0, "units": 0},
    {"k": "pokraska", "service": "Покраска диска", "base": 1500, "per": 100, "units": 0},
    {"k": "pravka", "service": "Правка диска", "base": 1000, "per": 80, "units": 0},
    {"k": "protochka", "service": "Проточка", "base": 800, "per": 60, "units": 0},
    {"k": "remont", "service": "Ремонт шин", "base": 400, "per": 30, "units": 0},
    {"k": "dimet", "service": "Димет / сварка", "base": 200, "per": 0, "units": 0},
]
SIZES = list(range(13, 23))  # R13 .. R22
PAINT_COLORS = ["черный глянец", "черный сатин", "графит (мерседес)", "алюмохром",
                "австр. серебро", "со своим цветом"]
PHONE = "8 (8352) 59-07-99"
ADDRESS = "Мясокомбинатский проезд, 14к1, Чебоксары"


def load_token() -> str:
    token = os.getenv("TELEGRAM_CALC_TOKEN", "")
    cfg = PROJECT_DIR / "telegram_calc_config.json"
    if cfg.exists():
        try:
            token = json.loads(cfg.read_text(encoding="utf-8")).get("telegram_calc_token") or token
        except (OSError, ValueError):
            pass
    if not token:
        print("[!] Задайте TELEGRAM_CALC_TOKEN (или telegram_calc_config.json)")
    return token


# ------------------------------------------------------------- telegram api
def api(method: str, token: str, **kwargs):
    url = f"{TELEGRAM_API}/bot{token}/{method}"
    r = requests.post(url, json=kwargs, timeout=60)
    try:
        data = r.json()
    except ValueError:
        return {"ok": False, "error_description": r.text}
    return data


def send(chat_id, token, text, buttons=None):
    payload = {"chat_id": chat_id, "text": text, "parse_mode": "HTML"}
    if buttons:
        payload["reply_markup"] = {"inline_keyboard": buttons}
    return api("sendMessage", token, **payload)


def keyboard(callback_tuples: list[tuple[str, str]], width: int = 2) -> list[list[dict]]:
    rows: list[list[dict]] = []
    for i in range(0, len(callback_tuples), width):
        rows.append([{"text": label, "callback_data": data} for label, data in callback_tuples[i:i + width]])
    return rows


def build_menu() -> str:
    lines = ["🛞 <b>Калькулятор PROTECTOR</b>", "Выберите услугу:"]
    return "\n".join(lines)


def fmt(price: int) -> str:
    return f"{price:,}".replace(",", " ") + " ₽"


# ---------------------------------------------------------------- state/calc
STATE: dict[int, dict] = {}


def calc_price(service: dict, size: int | None, color: str | None = None, count: int | None = None) -> int:
    price = service["base"] + ((size or 0) * service["per"])
    if count:
        price *= count
    return price


def quote_text(state: dict) -> str:
    sv = SERVICES[state["sv"]]
    size = state.get("size")
    color = state.get("color")
    price = calc_price(sv, size, color)
    lines = ["🛞 <b>Ваш расчёт PROTECTOR</b>",
             f"Услуга: {sv['service']}",
             f"Диаметр: {f'R{size}' if size else '—'}"]
    if sv["k"] == "pokraska":
        lines.append(f"Цвет: {color or 'свой'}")
    lines.append("")
    lines.append(f"💰 <b>{fmt(price)}</b>")
    lines.append("")
    lines.append("🚗 Точная цена после осмотра.")
    lines.append(f"📞 {PHONE}\n📍 {ADDRESS}")
    return "\n".join(lines)


# ------------------------------------------------------------------ update
def do_update(chat_id: int, token: str) -> None:
    send(chat_id, token, "⬇️ Скачиваю обновление…")
    try:
        r = requests.get(GITHUB_UPDATE, timeout=120, stream=True)
        r.raise_for_status()
        with tempfile.NamedTemporaryFile(suffix=".zip", delete=False) as tmp:
            for chunk in r.iter_content(65536):
                tmp.write(chunk)
            tmp_path = Path(tmp.name)
        if not zipfile.is_zipfile(tmp_path):
            raise ValueError("Файл не является ZIP")
        backed_up = 0
        with zipfile.ZipFile(tmp_path) as z:
            for name in z.namelist():
                if name.endswith("/"):
                    continue
                rel = name.split("/", 1)[-1]
                if not rel:
                    continue
                target = (PROJECT_DIR / rel).resolve()
                if not str(target).startswith(str(PROJECT_DIR)) or target.name in ("avito_dialogs.db", "config.json"):
                    continue
                if target.exists():
                    bak = target.with_suffix(target.suffix + ".bak")
                    shutil.copy2(target, bak)
                    backed_up += 1
                z.extract(name, PROJECT_DIR)
        tmp_path.unlink(missing_ok=True)
        send(chat_id, token, f"✅ Обновлено. Файлов: {len(list(PROJECT_DIR.glob('*.py')))} (бэкапов: {backed_up}). "
                             "Перезапустите бота.")
    except Exception as exc:  # noqa: BLE001
        send(chat_id, token, f"⚠️ Ошибка обновления: {exc}")


# ------------------------------------------------------------------- handle
def handle_message(token: str, chat_id: int, text: str) -> None:
    text = (text or "").strip()
    if text == "/start" or text == "Меню":
        buttons = keyboard([(sv["service"], f"sv:{i}") for i, sv in enumerate(SERVICES)])
        send(chat_id, token, "🛞 <b>PROTECTOR</b> — калькулятор шиномонтажа и покраски дисков.\nВыберите услугу:", buttons)
        return
    if text == "/update":
        do_update(chat_id, token)
        return
    # Прямой ввод текста — пробуем угадать услугу.
    matched = next((i for i, sv in enumerate(SERVICES)
                    if any(k in text.lower() for k in sv["service"].lower().split())), None)
    if matched is not None:
        STATE[chat_id] = {"sv": matched}
        start_service(token, chat_id)
        return
    if text == "/help":
        send(chat_id, token, "Команды: /start — меню, /update — обновление, /price — прайс.")
        return
    if text == "/price":
        send(chat_id, token, build_price_text())
        return
    send(chat_id, token, "Нажмите /start, чтобы открыть меню, или выберите кнопку ниже 🙌")


def start_service(token: str, chat_id: int) -> None:
    st = STATE[chat_id]
    sv = SERVICES[st["sv"]]
    if sv["units"]:
        buttons = keyboard([(f"{n} колеса", f"cnt:{n}") for n in (2, 4)] + [("1 колесо", "cnt:1")], width=2)
        send(chat_id, token, f"Сколько колёс? ({sv['service']})", buttons)
    else:
        ask_size(token, chat_id)


def ask_size(token: str, chat_id: int) -> None:
    buttons = keyboard([(f"R{s}", f"sz:{s}") for s in SIZES], width=5)
    send(chat_id, token, "Диаметр диска:", buttons)


def confirm_color(token: str, chat_id: int) -> None:
    buttons = keyboard([(c, f"cl:{i}") for i, c in enumerate(PAINT_COLORS)], width=1)
    send(chat_id, token, "Выберите цвет:", buttons)


def handle_callback(token: str, chat_id: int, data: str, cb_id: str) -> None:
    st = STATE.setdefault(chat_id, {"sv": 0})
    if data.startswith("sv:"):
        st["sv"] = int(data.split(":")[1])
        start_service(token, chat_id)
    elif data.startswith("cnt:"):
        st["count"] = int(data.split(":")[1])
        ask_size(token, chat_id)
    elif data.startswith("sz:"):
        raw = data.split(":")[1]
        st["size"] = None if raw == "no" else int(raw)
        sv = SERVICES[st["sv"]]
        if sv["k"] == "pokraska":
            confirm_color(token, chat_id)
        else:
            send(chat_id, token, quote_text(st))
    elif data.startswith("cl:"):
        idx = int(data.split(":")[1])
        color = PAINT_COLORS[idx] if 0 <= idx < len(PAINT_COLORS) else "свой"
        st["color"] = color
        if color == "со своим цветом":
            st["color"] = "свой цвет"
        send(chat_id, token, quote_text(st))
    elif data == "restart":
        STATE.pop(chat_id, None)
        handle_message(token, chat_id, "/start")
    api("answerCallbackQuery", token, callback_query_id=cb_id)


def build_price_text() -> str:
    return "\n".join([f"• {sv['service']} — от {sv['base']:,} ₽".replace(",", " ") for sv in SERVICES])


# ------------------------------------------------------------------- main
def main() -> int:
    token = load_token()
    if not token:
        return 1
    print(f"[i] Калькулятор запущен. @ https://t.me/ ... (token len {len(token)})")
    offset = 0
    while True:
        try:
            data = api("getUpdates", token, offset=offset, timeout=30)
            if not data.get("ok"):
                time.sleep(3)
                continue
            for upd in data.get("result", []):
                offset = upd["update_id"] + 1
                if "message" in upd:
                    msg = upd["message"]
                    chat_id = int(msg["chat"]["id"])
                    text = str(msg.get("text") or "")
                    handle_message(token, chat_id, text)
                elif "callback_query" in upd:
                    cb = upd["callback_query"]
                    chat_id = int(cb["message"]["chat"]["id"])
                    handle_callback(token, chat_id, str(cb.get("data", "")), str(cb["id"]))
        except Exception as exc:  # noqa: BLE001
            print(f"[!] {exc}")
            time.sleep(3)


if __name__ == "__main__":
    sys.exit(main())