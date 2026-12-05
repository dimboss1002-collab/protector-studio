"""Avito-daemon «PROTECTOR» (Чебоксары).

Автономный демон, который:
  * каждые POLL_SECONDS опрашивает сообщения Avito Messenger API;
  * хранит историю диалогов в SQLite (avito_dialogs.db);
  * отвечает быстрее живого менеджера — по прайсу PROTECTOR;
  * распознаёт потенциальных клиентов (телефон / «сколько стоит») и
    отправляет лиды в указанный Telegram-чат.

Конфигурация (через переменные окружения либо JSON-файл avito_config.json):
  AVITO_USER_ID       — аккаунт Avito (число)
  AVITO_SESSION        — куки сессии в формате 'bl=...; uid=...'
  TELEGRAM_BOT_TOKEN   — токен бота, который получает лиды
  TELEGRAM_CHAT_ID     — чат/пользователь для отправки лидов
  POLL_SECONDS         — период опроса (по умолчанию 5)

Точки API Avito Messenger в коде вынесены в отдельные методы и могут
слегка отличаться для вашего аккаунта — при необходимости поправьте URL в
AVITO_API_BASE / методах AvitoMessenger.
"""
from __future__ import annotations

import json
import logging
import os
import re
import sqlite3
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import requests

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("avito-daemon")

PROJECT_DIR = Path(__file__).resolve().parent
DEFAULT_CONFIG = {
    "avito_user_id": "",
    "avito_session": "",            # 'bl=...; uid=...'
    "telegram_bot_token": "",
    "telegram_chat_id": "",
    "telegram_auth_users": [],      # telegram user_id, которым отвечаем о статусе
    "poll_seconds": 5,
    "db_path": "avito_dialogs.db",
    "avito_api_base": "https://www.avito.ru",
    "greeting": ("PROTECTOR · покраска и ремонт дисков, шиномонтаж. "
                 "Чебоксары, Мясокомбинатский проезд, 14к1 (ежедневно 09:00–20:00)"),
}

# ------------------------------------------------------------------ prices
# Категория -> список услуг с базовой ценой и коэффициентом от диаметра.
PRICES: list[dict[str, Any]] = [
    {"service": "покраска диска", "base": 1500, "per_size": 100,
     "note": "цвет под заказ, гарантия 2 года", "keywords": ["покраска", "покрасить", "цвет", "перекрас"]},
    {"service": "правка диска", "base": 1000, "per_size": 80,
     "note": "без снятия покрытия", "keywords": ["правка", "выправить", "погнут", "биение"]},
    {"service": "проточка", "base": 800, "per_size": 60,
     "note": "в носки, грыжа", "keywords": ["проточк", "носки", "грыжа", "проточить"]},
    {"service": "ремонт шин (жгут/заплатка)", "base": 400, "per_size": 30,
     "note": "жгут и горячая вулканизация", "keywords": ["прокол", "ремонт шин", "жгут", "заплат", "груша"]},
    {"service": "балансировка (4 колеса)", "base": 800, "per_size": 0,
     "note": "снятие/установка + балансировка", "keywords": ["балансир", "шиномонтаж", "переобуть", "переобув"]},
    {"service": "димет (как услуга)", "base": 200, "per_size": 0,
     "note": "аргоновая сварка по запросу", "keywords": ["димет", "сварк", "аргон"]},
]

LEAD_HINTS = re.compile(r"\+?\d[\d\s()\-]{8,}\d|(тел|звон|связат|номер|сколько стоит|прайс)", re.I)

# Правила Авито: телефон, мессенджеры и внешние ссылки в чат отправлять нельзя (блокировка профиля)
_PHONE_RE = re.compile(
    r"(?<!\d)(?:\+7|8)[\s\-()]*\d{3,4}[\s\-()]*\d{2,3}[\s\-()]*\d{2}[\s\-()]*\d{2}(?!\d)"
    r"|(?<!\d)\d{10,11}(?!\d)"
)
_MESSENGER_RE = re.compile(
    r"\b(?:telegram\w*|телеграм\w*|whats?\s?app\w*|ватсап\w*|вотсап\w*|viber|вайбер\w*"
    r"|skype|скайп\w*|tg|вк|vk|вконтакте)\b",
    re.I,
)
_LINK_RE = re.compile(
    r"(?:https?://|www\.)\S+|\b(?:wa\.me|t\.me|vk\.me|telegram\.me|api\.whatsapp\.com)\S*",
    re.I,
)


def sanitize_for_avito(text: str) -> str:
    """Вырезает телефоны, мессенджеры и ссылки перед отправкой в чат Авито."""
    t = (text or "").strip()
    if not t:
        return "Здравствуйте! Пришлите фото дисков в этот чат Авито — рассчитаем стоимость."
    t = _LINK_RE.sub(" ", t)
    t = _MESSENGER_RE.sub(" ", t)
    t = _PHONE_RE.sub(" ", t)
    t = re.sub(r"\(\s*\)|\[\s*\]", " ", t)
    t = re.sub(r"[ \t]{2,}", " ", t)
    t = re.sub(r"\s+([,.;:!?])", r"\1", t)
    t = re.sub(r"([,;:])(?:\s*[,;:])+", r"\1", t)
    t = re.sub(r"\n{3,}", "\n\n", t).strip(" ,;:-—\n")
    if len(re.findall(r"[А-Яа-яЁёA-Za-z]", t)) < 10:
        return "Здравствуйте! Пришлите фото дисков в этот чат Авито — рассчитаем стоимость."
    return t


# ------------------------------------------------------------------ storage
class Store:
    """SQLite-память диалогов и лидов."""

    def __init__(self, db_path: str | Path) -> None:
        self.conn = sqlite3.connect(str(db_path), check_same_thread=False)
        self.conn.execute("PRAGMA journal_mode=WAL")
        self._migrate()

    def _migrate(self) -> None:
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS dialogs(
                chat_id TEXT PRIMARY KEY,
                name TEXT DEFAULT '',
                last_mid INTEGER DEFAULT 0,
                updated_at TEXT
            );
            CREATE TABLE IF NOT EXISTS messages(
                seq INTEGER PRIMARY KEY AUTOINCREMENT,
                chat_id TEXT, mid INTEGER, dir TEXT, text TEXT, ts TEXT
            );
            CREATE TABLE IF NOT EXISTS leads(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                chat_id TEXT, text TEXT, created_at TEXT
            );
            """
        )
        self.conn.commit()

    def cursor(self, chat_id: str) -> int:
        row = self.conn.execute("SELECT last_mid FROM dialogs WHERE chat_id=?", (chat_id,)).fetchone()
        return int(row[0]) if row else 0

    def touch(self, chat_id: str, name: str = "", last_mid: int | None = None) -> None:
        cur = self.cursor(chat_id) if last_mid is None else last_mid
        self.conn.execute(
            "INSERT INTO dialogs(chat_id,name,last_mid,updated_at) VALUES(?,?,?,?) "
            "ON CONFLICT(chat_id) DO UPDATE SET name=excluded.name, last_mid=excluded.last_mid, updated_at=excluded.updated_at",
            (chat_id, name, cur, datetime.now().isoformat(timespec="seconds")),
        )
        self.conn.commit()

    def save_message(self, chat_id: str, mid: int, direction: str, text: str) -> None:
        self.conn.execute(
            "INSERT INTO messages(chat_id,mid,dir,text,ts) VALUES(?,?,?,?,?)",
            (chat_id, mid, direction, text, datetime.now().isoformat(timespec="seconds")),
        )
        self.conn.commit()

    def add_lead(self, chat_id: str, text: str) -> bool:
        row = self.conn.execute(
            "SELECT 1 FROM leads WHERE chat_id=? AND text=?", (chat_id, text[:400])
        ).fetchone()
        if row:
            return False
        self.conn.execute(
            "INSERT INTO leads(chat_id,text,created_at) VALUES(?,?,?)",
            (chat_id, text[:400], datetime.now().isoformat(timespec="seconds")),
        )
        self.conn.commit()
        return True


# ------------------------------------------------------------------ pricing
def price_for(keywords: str) -> Optional[str]:
    """Возвращает строку прайса по запросу (или None, если не найдено)."""
    text = keywords.lower()
    for item in PRICES:
        if any(k in text for k in item["keywords"]):
            size = None
            m = re.search(r"r\s*(\d{2})", text)
            if m:
                size = int(m.group(1))
            price = item["base"] + (size * item["per_size"] if size else 0)
            opt = f" (R{size})" if size else ""
            lines = [f"💿 {item['service']}{opt}"]
            lines.append(f"Цена: от {price:,} ₽".replace(",", " "))
            if item["note"]:
                lines.append(f"ℹ️ {item['note']}")
            return "\n".join(lines)
    return None


FULL_PRICE = (
    "🛞 *Прайс PROTECTOR (Чебоксары):*\n" + "\n".join(
        f"• {i['service']} — от {i['base']:,} ₽".replace(",", " ")
        for i in PRICES
    ) + "\n\nМясокомбинатский проезд, 14к1 (ежедневно 09:00–20:00). "
        "Пришлите фото дисков в этот чат Авито или нажмите «Позвонить» в объявлении"
)


# ---------------------------------------------------------------- avito api
class AvitoMessenger:
    """Обёртка над Avito Messenger API (неофициальный клиент)."""

    def __init__(self, user_id: str, session: str, api_base: str) -> None:
        self.user_id = user_id
        self.session = requests.Session()
        self.api_base = api_base.rstrip("/")
        try:
            self.session.cookies.update({k.strip(): v for part in session.split(";") if "=" in part
                                         for k, v in [part.split("=", 1)]})
        except Exception:  # noqa: BLE001
            log.warning("Не удалось разобрать AVITO_SESSION")

    def get_dialogs(self) -> list[dict[str, Any]]:
        r = self.session.get(
            f"{self.api_base}/web/1/messenger/{self.user_id}/dialogs",
            params={"limit": 50},
            timeout=15,
        )
        r.raise_for_status()
        data = r.json()
        items = data.get("dialogs") or data.get("conversations") or data.get("result") or []
        return items if isinstance(items, list) else []

    def get_messages(self, dialog_id: str, after: int = 0) -> list[dict[str, Any]]:
        r = self.session.get(
            f"{self.api_base}/web/1/messenger/dialog/{dialog_id}/messages",
            params={"after": after, "limit": 50},
            timeout=15,
        )
        r.raise_for_status()
        data = r.json()
        return data.get("messages") or data.get("result") or []

    def send(self, dialog_id: str, text: str) -> None:
        r = self.session.post(
            f"{self.api_base}/web/1/messenger/{self.user_id}/send",
            json={"dialog_id": dialog_id, "type": "text", "text": text, "offer": False},
            timeout=15,
        )
        r.raise_for_status()


def _normalize_message(item: dict[str, Any]) -> tuple[str, int, str]:
    chat_id = str(item.get("chat_id") or item.get("dialog_id") or item.get("id"))
    mid = int(item.get("mid") or item.get("message_id") or item.get("id") or 0)
    text = str(item.get("text") or item.get("message") or item.get("content") or "")
    return chat_id, mid, text


def _telegram_send(bot_token: str, chat_id: str, text: str) -> bool:
    url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
    try:
        r = requests.post(url, json={"chat_id": chat_id, "text": text, "parse_mode": "Markdown"}, timeout=15)
        return r.status_code == 200
    except requests.RequestException as exc:
        log.warning("Telegram lead send failed: %s", exc)
        return False


# ------------------------------------------------------------------- daemon
@dataclass
class App:
    cfg: dict[str, Any]
    store: Optional[Store] = None
    messenger: Optional[AvitoMessenger] = None
    last_error: str = ""

    def setup(self) -> None:
        self.store = Store(self.cfg["db_path"])
        if self.cfg.get("avito_user_id") and self.cfg.get("avito_session"):
            self.messenger = AvitoMessenger(
                self.cfg["avito_user_id"], self.cfg["avito_session"], self.cfg["avito_api_base"]
            )
        else:
            log.warning("Avito-креденшелы пустые — демон работает в режиме «только логирование».")

    def handle_lead(self, chat_id: str, text: str) -> None:
        if not (self.cfg.get("telegram_bot_token") and self.cfg.get("telegram_chat_id")):
            log.info("Лида некому отправлять (не задан Telegram). lead=%s", chat_id)
            return
        if self.store.add_lead(chat_id, text):
            msg = (f"🔥 *Новый лид PROTECTOR*\nChat: `{chat_id}`\n——\n{text}\n——\n"
                   f"{datetime.now().strftime('%d.%m.%Y %H:%M')}")
            _telegram_send(self.cfg["telegram_bot_token"], self.cfg["telegram_chat_id"], msg)
            log.info("Lead forwarded: %s", chat_id)

    def tick(self) -> int:
        if not self.messenger:
            time.sleep(float(self.cfg["poll_seconds"]))
            return 0
        handled = 0
        try:
            dialogs = self.messenger.get_dialogs()
        except Exception as exc:  # noqa: BLE001
            log.warning("Опрос диалогов не удался: %s", exc)
            return 0
        for dlg in dialogs[:20]:
            dialog_id = str(dlg.get("chat_id") or dlg.get("dialog_id") or dlg.get("id"))
            title = str(dlg.get("peer") or dlg.get("title") or dlg.get("user") or "")
            cur = self.store.cursor(dialog_id)
            try:
                msgs = self.messenger.get_messages(dialog_id, after=cur)
            except Exception as exc:  # noqa: BLE001
                log.warning("Чтение диалога %s: %s", dialog_id, exc)
                continue
            if not msgs:
                continue
            latest = cur
            for item in sorted(msgs, key=lambda m: int(m.get("mid") or m.get("message_id") or m.get("id") or 0)):
                chat_id, mid, text = _normalize_message(item)
                if mid <= cur or not text:
                    continue
                if mid > latest:
                    latest = mid
                direction = "in"
                self.store.save_message(chat_id, mid, direction, text)
                answer = price_for(text)
                if answer is None and ("привет" in text.lower() or "здравств" in text.lower()):
                    answer = f"{self.cfg['greeting']}\n\n{FULL_PRICE}"
                if answer is None:
                    answer = (f"Спасибо за обращение в PROTECTOR! Ответим в ближайшее время.\n"
                              f"Пришлите фото дисков в этот чат Авито — рассчитаем стоимость. "
                              f"Или нажмите «Позвонить» в объявлении.")
                answer = sanitize_for_avito(answer)
                try:
                    self.messenger.send(chat_id, answer)
                    self.store.save_message(chat_id, mid, "out", answer)
                except Exception as exc:  # noqa: BLE001
                    log.warning("Отправка в %s: %s", chat_id, exc)
                if LEAD_HINTS.search(text):
                    self.handle_lead(chat_id, text)
                handled += 1
            self.store.touch(dialog_id, title, latest)
        return handled


def load_config() -> dict[str, Any]:
    cfg = dict(DEFAULT_CONFIG)
    env_map = {
        "avito_user_id": "AVITO_USER_ID",
        "avito_session": "AVITO_SESSION",
        "telegram_bot_token": "TELEGRAM_BOT_TOKEN",
        "telegram_chat_id": "TELEGRAM_CHAT_ID",
        "poll_seconds": "POLL_SECONDS",
    }
    for key, env in env_map.items():
        if os.getenv(env):
            cfg[key] = os.getenv(env)
    if cfg["poll_seconds"]:
        try:
            cfg["poll_seconds"] = int(cfg["poll_seconds"])
        except (TypeError, ValueError):
            cfg["poll_seconds"] = 5
    config_path = PROJECT_DIR / "avito_config.json"
    if config_path.exists():
        try:
            cfg.update(json.loads(config_path.read_text(encoding="utf-8")))
        except (OSError, ValueError) as exc:
            log.warning("Не читается %s: %s", config_path, exc)
    return cfg


def main(argv: list[str] | None = None) -> int:
    args = argv or sys.argv[1:]
    once = "--once" in args
    cfg = load_config()
    app = App(cfg)
    app.setup()

    if "--prices" in args or "--price" in args:
        print(FULL_PRICE)
        return 0

    log.info("Запуск avito-daemon. Интервал: %ss (once=%s)", cfg["poll_seconds"], once)
    while True:
        try:
            n = app.tick()
            if n:
                log.info("Обработано сообщений: %d", n)
        except Exception as exc:  # noqa: BLE001
            log.error("Ошибка цикла: %s", exc)
            app.last_error = str(exc)
            if once:
                return 1
        if once:
            return 0
        time.sleep(float(cfg["poll_seconds"]))


if __name__ == "__main__":
    raise SystemExit(main())