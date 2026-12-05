"""Фоновый обработчик сообщений и уведомлений о записях.

Поддерживаются три канала:
* Telegram — полноценный long-polling бот на getUpdates (без сторонних библиотек);
* Авито — опрос новых сообщений через API мессенджера (нужны ключи в config.json);
* ВКонтакте — Long Poll для сообщений сообщества (нужен токен группы).

Без ключей каналы работают в режиме «выключено» и не мешают кассе.
"""
from __future__ import annotations

import json
import threading
import time
from datetime import datetime
from typing import Any, Callable

import requests

from ai_consultant import AIConsultant, ConsultantReply
from config_manager import ConfigManager
from database import Database

TELEGRAM_API = "https://api.telegram.org/bot{token}/{method}"
AVITO_API = "https://api.avito.ru"
VK_API = "https://api.vk.com/method"


def format_booking_message(booking: dict[str, Any]) -> str:
    lines = ["🛞 Новая запись в PROTECTOR"]
    for label, key in (
        ("Клиент", "name"),
        ("Телефон", "phone"),
        ("Автомобиль", "car"),
        ("Радиус", "radius"),
        ("Услуга", "service"),
        ("Желаемое время", "preferred_date"),
        ("Комментарий", "comment"),
    ):
        value = str(booking.get(key) or "").strip()
        if value:
            lines.append(f"{label}: {value}")
    lines.append(f"Получено: {datetime.now().strftime('%d.%m.%Y %H:%M')}")
    return "\n".join(lines)


class Notifier:
    """Отправка уведомлений о записях в Telegram и запись в журнал."""

    def __init__(self, db: Database, config: ConfigManager) -> None:
        self.db = db
        self.config = config

    def telegram_enabled(self) -> bool:
        return bool(str(self.config.get("telegram.bot_token", "") or "").strip())

    def send_telegram(self, text: str, chat_id: str | None = None) -> tuple[bool, str]:
        token = str(self.config.get("telegram.bot_token", "") or "").strip()
        target = str(chat_id or self.config.get("telegram.admin_chat_id", "") or "").strip()
        if not token:
            return False, "Не задан токен Telegram-бота"
        if not target:
            return False, "Не задан chat_id получателя"
        try:
            response = requests.post(
                TELEGRAM_API.format(token=token, method="sendMessage"),
                json={"chat_id": target, "text": text, "disable_web_page_preview": True},
                timeout=20,
            )
            payload = response.json()
        except (requests.RequestException, ValueError) as exc:
            return False, f"{type(exc).__name__}: {exc}"
        if not payload.get("ok"):
            return False, str(payload.get("description") or "Telegram отклонил сообщение")
        return True, ""

    def notify_booking(self, booking: dict[str, Any], booking_id: int | None = None) -> tuple[bool, str]:
        text = format_booking_message(booking)
        ok, error = self.send_telegram(text)
        self.db.log_notification(
            channel="telegram",
            target=str(self.config.get("telegram.admin_chat_id", "") or ""),
            kind="booking",
            payload=text,
            status="sent" if ok else "skipped",
            error=error,
        )
        if booking_id is not None:
            self.db.update_booking_notification(booking_id, ok, error)
        return ok, error


class TelegramBot:
    """Long-polling бот: принимает сообщения и отвечает как AI-приёмщик."""

    def __init__(self, db: Database, config: ConfigManager, consultant: AIConsultant) -> None:
        self.db = db
        self.config = config
        self.consultant = consultant
        self.notifier = Notifier(db, config)
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None
        self._offset = 0
        self.status = "idle"
        self.last_error = ""
        self.handled = 0

    @property
    def token(self) -> str:
        return str(self.config.get("telegram.bot_token", "") or "").strip()

    def _api(self, method: str, **params: Any) -> dict[str, Any]:
        response = requests.post(
            TELEGRAM_API.format(token=self.token, method=method),
            json=params,
            timeout=60,
        )
        return response.json()

    def start(self) -> bool:
        if not self.token:
            self.status = "disabled"
            return False
        if self._thread and self._thread.is_alive():
            return True
        self._stop.clear()
        self._thread = threading.Thread(target=self._loop, name="telegram-bot", daemon=True)
        self._thread.start()
        self.status = "running"
        return True

    def stop(self) -> None:
        self._stop.set()
        self.status = "stopped"

    def _loop(self) -> None:
        while not self._stop.is_set():
            try:
                payload = self._api(
                    "getUpdates",
                    offset=self._offset,
                    timeout=25,
                    allowed_updates=["message"],
                )
                if not payload.get("ok"):
                    self.last_error = str(payload.get("description") or "Telegram error")
                    self.status = "error"
                    time.sleep(5)
                    continue
                for update in payload.get("result", []):
                    self._offset = int(update["update_id"]) + 1
                    message = update.get("message") or {}
                    self._handle(message)
                self.status = "running"
            except Exception as exc:  # сеть может пропадать
                self.last_error = f"{type(exc).__name__}: {exc}"[:300]
                self.status = "error"
                time.sleep(5)

    def _handle(self, message: dict[str, Any]) -> None:
        text = (message.get("text") or "").strip()
        chat_id = (message.get("chat") or {}).get("id")
        if not text or chat_id is None:
            return
        session_id = f"tg{chat_id}"
        self.db.ensure_chat_session(session_id, channel="telegram")
        self.db.add_chat_message(session_id, "user", text)
        history = self.db.chat_history_for_ai(session_id, limit=16)
        if history and history[-1]["content"] == text:
            history = history[:-1]
        reply: ConsultantReply = self.consultant.answer(history, text)
        self.db.add_chat_message(session_id, "assistant", reply.text)
        if reply.booking:
            booking_id = self.db.add_booking(session_id=session_id, **self._booking_fields(reply.booking))
            self.notifier.notify_booking(reply.booking, booking_id)
        try:
            self._api("sendMessage", chat_id=chat_id, text=reply.text)
        except Exception:
            pass
        self.handled += 1

    @staticmethod
    def _booking_fields(payload: dict[str, Any]) -> dict[str, str]:
        return {
            "name": str(payload.get("name") or ""),
            "phone": str(payload.get("phone") or ""),
            "car": str(payload.get("car") or ""),
            "radius": str(payload.get("radius") or ""),
            "service": str(payload.get("service") or ""),
            "preferred_date": str(payload.get("preferred_date") or ""),
            "comment": str(payload.get("comment") or ""),
        }


class AvitoChannel:
    """Опрос сообщений Авито. Без ключей — выключен, без падений."""

    def __init__(self, db: Database, config: ConfigManager) -> None:
        self.db = db
        self.config = config
        self.last_error = ""

    @property
    def enabled(self) -> bool:
        return bool(str(self.config.get("avito.access_token", "") or "").strip())

    def poll(self) -> list[dict[str, Any]]:
        if not self.enabled:
            return []
        headers = {
            "Authorization": f"Bearer {self.config.get('avito.access_token', '')}",
            "Content-Type": "application/json",
        }
        try:
            response = requests.get(
                f"{AVITO_API}/messenger/v3/web/accounts/self/chats",
                headers=headers,
                timeout=30,
            )
            if response.status_code != 200:
                self.last_error = f"HTTP {response.status_code}"
                return []
            return list((response.json() or {}).get("chats") or [])
        except (requests.RequestException, ValueError) as exc:
            self.last_error = f"{type(exc).__name__}: {exc}"
            return []


class VKChannel:
    """Long Poll ВКонтакте для сообщений сообщества."""

    def __init__(self, db: Database, config: ConfigManager, consultant: AIConsultant) -> None:
        self.db = db
        self.config = config
        self.consultant = consultant
        self.last_error = ""

    @property
    def enabled(self) -> bool:
        return bool(
            str(self.config.get("vk.access_token", "") or "").strip()
            and str(self.config.get("vk.group_id", "") or "").strip()
        )

    def _call(self, method: str, **params: Any) -> dict[str, Any]:
        params.update(
            {
                "access_token": self.config.get("vk.access_token", ""),
                "v": "5.199",
            }
        )
        response = requests.post(f"{VK_API}/{method}", data=params, timeout=40)
        return response.json()

    def handle(self, user_id: str, text: str) -> str:
        session_id = f"vk{user_id}"
        self.db.ensure_chat_session(session_id, channel="vk")
        self.db.add_chat_message(session_id, "user", text)
        history = self.db.chat_history_for_ai(session_id, limit=16)[:-1]
        reply = self.consultant.answer(history, text)
        self.db.add_chat_message(session_id, "assistant", reply.text)
        if reply.booking:
            booking_id = self.db.add_booking(session_id=session_id, **TelegramBot._booking_fields(reply.booking))
            Notifier(self.db, self.config).notify_booking(reply.booking, booking_id)
        try:
            self._call(
                "messages.send",
                user_id=user_id,
                message=reply.text,
                random_id=int(time.time() * 1000) % 1000000,
            )
        except Exception:
            pass
        return reply.text


class BotWorker:
    """Единая точка запуска фоновых каналов из Streamlit."""

    def __init__(self, db: Database, config: ConfigManager, consultant: AIConsultant) -> None:
        self.db = db
        self.config = config
        self.consultant = consultant
        self.telegram = TelegramBot(db, config, consultant)
        self.avito = AvitoChannel(db, config)
        self.vk = VKChannel(db, config, consultant)
        self.notifier = Notifier(db, config)
        self._thread: threading.Thread | None = None
        self._stop = threading.Event()

    def start(self) -> dict[str, str]:
        started = {"telegram": "disabled", "avito": "disabled", "vk": "disabled"}
        if self.telegram.start():
            started["telegram"] = "running"
        if self.avito.enabled:
            started["avito"] = "polling"
        if self.vk.enabled:
            started["vk"] = "ready"
        return started

    def stop(self) -> None:
        self.telegram.stop()

    def status(self) -> dict[str, Any]:
        return {
            "telegram": self.telegram.status if self.telegram.token else "disabled",
            "telegram_error": self.telegram.last_error,
            "telegram_handled": self.telegram.handled,
            "avito": "enabled" if self.avito.enabled else "disabled",
            "vk": "enabled" if self.vk.enabled else "disabled",
        }

    def notify(self, booking: dict[str, Any], booking_id: int | None = None) -> tuple[bool, str]:
        return self.notifier.notify_booking(booking, booking_id)


def send_test_notification(db: Database, config: ConfigManager) -> tuple[bool, str]:
    notifier = Notifier(db, config)
    text = (
        "✅ PROTECTOR: тестовое уведомление\n"
        "Канал Telegram настроен верно, новые записи будут приходить сюда."
    )
    return notifier.send_telegram(text)


__all__ = [
    "Notifier",
    "TelegramBot",
    "AvitoChannel",
    "VKChannel",
    "BotWorker",
    "format_booking_message",
    "send_test_notification",
]
