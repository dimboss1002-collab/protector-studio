"""Авито-бот для студии PROTECTOR.

Локальный автоответчик на сообщения Авито с использованием Нейрозала (DeepSeek v4.1).
Запускается в фоновом режиме через Playwright persistent context — сессия сохраняется,
логин однократный, дальше работает автоматически до разлогина.

Функции:
 1. Запуск в persistent браузере (папка avito_profile)
 2. Автоматическая авторизация при первом запуске
 3. Мониторинг новых сообщений с интервалом 12 секунд
 4. Генерация ответов через Нейрозал (bot_brain.ask_brain) по актуальному прайсу
 5. Жёсткие фильтры защиты от чужих объявлений, поддержки и системных блоков
"""
from __future__ import annotations

import json
import logging
import re
import sqlite3
import sys
import time
from datetime import datetime
from logging.handlers import RotatingFileHandler
from pathlib import Path
from typing import Any
from urllib.parse import urlsplit

from bot_brain import ask_brain, sanitize_for_avito, clean_llm_text, get_pricelist
from pid_lock import acquire_pid_lock

try:  # playwright нужен только демону; Касса импортирует модуль без него
    from playwright.sync_api import sync_playwright, Page, BrowserContext
    _PLAYWRIGHT_OK = True
except Exception:  # noqa: BLE001
    sync_playwright = None
    Page = Any  # type: ignore[assignment]
    BrowserContext = Any  # type: ignore[assignment]
    _PLAYWRIGHT_OK = False

APP_DIR = Path(__file__).resolve().parent
CONFIG_FILE = APP_DIR / "config.json"
PROFILE_DIR = APP_DIR / "avito_profile"
PRICE_FILE = APP_DIR / "pricelist.txt"
PROCESSED_FILE = APP_DIR / "processed_avito_chats.json"
HANDOVER_FILE = APP_DIR / "handover_chats.json"
KASSA_DB = APP_DIR / "kassa_desktop" / "kassa.db"
PID_FILE = APP_DIR / "avito_bot.pid"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        RotatingFileHandler(APP_DIR / "avito_bot.log", maxBytes=5 * 1024 * 1024, backupCount=3, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger("avito_bot")


def load_config() -> dict[str, Any]:
    """Загружает config.json из каталога приложения."""
    if not CONFIG_FILE.exists():
        log.warning(f"Config file not found: {CONFIG_FILE}")
        return {}
    try:
        return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception as e:
        log.error(f"Error loading config: {e}")
        return {}


def generate_avito_reply(messages_history: list[dict], config: dict | None = None) -> str:
    """Генерация ответа через единый модуль bot_brain."""
    cfg = config or load_config()
    return ask_brain(messages_history, cfg)


def load_processed() -> dict[str, str]:
    """Словарь {chat_key: текст превью последнего обработанного входящего}."""
    if not PROCESSED_FILE.exists():
        return {}
    try:
        data = json.loads(PROCESSED_FILE.read_text(encoding="utf-8"))
        return {str(k): str(v) for k, v in data.items()} if isinstance(data, dict) else {}
    except Exception as e:
        log.warning(f"Не удалось прочитать {PROCESSED_FILE.name}: {e}")
        return {}


def save_processed(processed: dict[str, str]) -> None:
    try:
        PROCESSED_FILE.write_text(json.dumps(processed, ensure_ascii=False, indent=1), encoding="utf-8")
    except Exception as e:
        log.error(f"Не удалось сохранить {PROCESSED_FILE.name}: {e}")


_CHAT_LINK_SELECTOR = "a[href*='/profile/messenger/channel/']"
_PREVIEW_TIME_RE = re.compile(r"^(?:\d{1,2}:\d{2}|сегодня|вчера|пн|вт|ср|чт|пт|сб|вс|\d{1,2}\.\d{1,2}(?:\.\d{2,4})?)$", re.I)
_SUPPORT_CHAT_RE = re.compile(r"поддержк\w*\s+авито|авито\s+поддержк\w*|команда\s+авито|клиентская\s+поддержка", re.I)
_SERVICE_LISTING_RE = re.compile(
    r"диск|покраск|проточк|шиномонтаж|правк|сварк|ремонт\s+литых|кол[ёе]с|резин|пескостру|вулканизац|хранение|балансировка",
    re.I,
)
_DISK_SALE_RE = re.compile(
    r"\b(куплю|продам|продажа|распродажа|авторазборка|запчасти)\b.*\b(диск|колесо|резина)",
    re.I,
)
_OUR_LISTING_RE = _SERVICE_LISTING_RE
_OWN_MARKERS = {"out", "own", "mine", "self", "sent", "outgoing", "right", "blue"}
_INCOMING_MARKERS = {"in", "incoming", "inbound", "received", "left", "beige"}
_PHONE_RE = re.compile(r"(?<!\d)(?:\+7|8)[\s\-()]*\d{3,4}[\s\-()]*\d{2,3}[\s\-()]*\d{2}[\s\-()]*\d{2}(?!\d)")
_PHONE_ANNOTATION = "[Ответ менеджера содержит телефон; дальнейшее общение передано человеку.]"
_PHOTO_ANNOTATION = "[Клиент приложил фото; содержимое изображения недоступно, нужна оценка мастера.]"
_ATTACHMENT_ANNOTATION = "[Вложение]"
_AUTH_ALERT_KEY = "auth:login-required"
_auth_alert_active = False

KASSA_ALERT_ENDPOINT = "http://127.0.0.1:8501/api/avito-alerts"

_BOOKING_RE = re.compile(
    r"запис\w*|записаться|запишите|"
    r"хочу\s+(?:бы\s+)?приехать|когда\s+(?:можно\s+)?приехать|подъехать|подъеду|подъедем|приеду|приехать|приезжать|"
    r"свободн\w*\s*(?:врем\w*|окн\w*|мест\w*)|есть\s+(?:ли\s+)?(?:окно|время|место)|"
    r"(?:могу|хотел(?:а)?|буду)\s+(?:приехать\s+)?(?:сегодня|завтра|послезавтра)|"
    r"\b(?:в|к|на)\s+\d{1,2}(?:[:.]\d{2})?\s*(?:час\w*|утра|дня|вечера)?\b|"
    r"\b(?:[01]?\d|2[0-3])[:.][0-5]\d\b",
    re.I,
)

_MANAGER_INTERVENTION_RE = re.compile(
    r"(?<!\d)(?:\+7|8)[\s\-()]*\d{3,4}[\s\-()]*\d{2,3}[\s\-()]*\d{2}[\s\-()]*\d{2}(?!\d)|"
    r"позвон\w*|перезвон\w*|набер\w*|я\s+мастер|администратор|менеджер",
    re.I,
)


def _is_booking_or_contact_request(text: str) -> bool:
    """Проверяет, содержит ли сообщение клиента запрос на запись, указание времени или телефон."""
    if not text:
        return False
    return bool(_BOOKING_RE.search(text) or _PHONE_RE.search(text))


def _send_kassa_http_alert(chat_key: str, name: str, text: str, chat_url: str) -> bool:
    """Отправляет уведомление в Кассу по HTTP (127.0.0.1:8501) для мгновенного показа баннера."""
    try:
        import urllib.request
        payload = json.dumps({
            "client_name": name,
            "message_preview": text[:500],
            "chat_url": chat_url,
            "chat_key": chat_key,
        }).encode("utf-8")
        req = urllib.request.Request(
            KASSA_ALERT_ENDPOINT,
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=3) as resp:
            return resp.status in (200, 201)
    except Exception as e:
        log.debug("HTTP alert to Kassa (%s) failed: %s", KASSA_ALERT_ENDPOINT, e)
        return False


def find_chat_links(page: Page, limit: int = 7) -> list:
    """Возвращает верхние ссылки на чаты из списка диалогов Авито."""
    try:
        links = page.locator(_CHAT_LINK_SELECTOR).all()
    except Exception:
        links = []
    return links[:limit]


def chat_link_info(link) -> tuple[str, str, str]:
    """Возвращает (key, name, preview) для ссылки на чат."""
    try:
        text = link.inner_text().strip()
    except Exception:
        text = ""
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    name = lines[0] if lines else ""
    body = [l for l in lines[1:] if not _PREVIEW_TIME_RE.match(l)]
    preview = body[-1] if body else ""
    href = ""
    try:
        href = link.get_attribute("href") or ""
    except Exception:
        href = ""
    key = f"href:{href}" if href else (f"name:{name}" if name else "")
    return key, name, preview


def _is_delivery_or_foreign_listing(page: Page) -> bool:
    """Проверяет отсутствие кнопок/ссылок «Купить», «Купить с доставкой»

    и системных плашек «можно заказать с Авито Доставкой».
    Если найдено — это чужое объявление, бот студии не должен отвечать.
    """
    try:
        has_delivery = page.evaluate("""() => {
            const text = (document.body ? document.body.innerText : '').toLowerCase();
            if (text.includes('можно заказать с авито доставкой') ||
                text.includes('можно заказать с доставкой') ||
                text.includes('заказ с авито доставкой')) {
                return true;
            }
            const nodes = document.querySelectorAll('button, a, [role="button"]');
            for (const el of nodes) {
                const t = (el.innerText || el.textContent || '').trim().toLowerCase();
                if (t === 'купить' ||
                    t === 'купить с доставкой' ||
                    t.startsWith('купить с доставкой') ||
                    t.startsWith('заказать с доставкой')) {
                    return true;
                }
            }
            return false;
        }""")
        return bool(has_delivery)
    except Exception as e:
        log.warning(f"Error checking foreign listing / delivery: {e}")
        return False


def _chat_has_our_listing(page: Page, card_text: str) -> tuple[bool, str]:
    """Проверяет ключевые слова студии PROTECTOR."""
    if not _OUR_LISTING_RE.search(card_text):
        return False, "sidebar card has no PROTECTOR service keywords"

    try:
        header_parts = page.evaluate("""() => {
          const selectors = [
            '[data-marker*="item-preview"]', '[data-marker*="item-info"]',
            '[data-marker*="item-card"]', '[data-marker*="item"]',
            '[data-marker*="listing"]', '[data-marker*="advert"]',
            '[data-marker*="offer"]', '[data-testid*="item"]',
            '[class*="item-preview"]', '[class*="ItemPreview"]',
            '[class*="item-card"]', 'a[href*="/item/"]', 'a[href*="/items/"]'
          ];
          const nodes = new Set();
          for (const selector of selectors) document.querySelectorAll(selector).forEach(el => nodes.add(el));
          return [...nodes].filter(el => el.getClientRects().length &&
            !el.closest('[data-marker="message"]') &&
            !el.closest('a[href*="/profile/messenger/channel/"]'))
            .map(el => (el.innerText || el.textContent || '').trim())
            .filter(text => text && text.length < 500);
        }""") or []
    except Exception as exc:
        log.debug("Could not inspect attached item header via DOM: %s", exc)
        header_parts = []
    header_text = " ".join(header_parts)
    if not _OUR_LISTING_RE.search(header_text):
        return False, "attached listing header missing or has no PROTECTOR service keywords"
    return True, header_text[:160]


def _message_role(el) -> str | None:
    """Только явные маркеры направления; неизвестные/системные блоки не входящие."""
    nodes = [el]
    try:
        nodes.append(el.locator("xpath=..").first)
    except Exception:
        pass
    tokens: set[str] = set()
    for node in nodes:
        for attr in ("data-marker", "class", "data-direction", "data-message-direction", "data-testid"):
            try:
                value = node.get_attribute(attr) or ""
            except Exception:
                continue
            # Split CSS camelCase and hashed class names without substring matches
            # such as 'count' -> 'out' or 'container' -> 'in'.
            value = re.sub(r"([a-z])([A-Z])", r"\1-\2", value)
            tokens.update(re.findall(r"[a-z]+", value.lower()))
    if tokens & {"system", "service", "notification"}:
        return None
    if tokens & _OWN_MARKERS:
        return "assistant"
    if tokens & _INCOMING_MARKERS:
        return "user"
    return None


def _clean_message_text(text: str) -> str:
    """Очищает текст сообщения от служебных строк времени и статусов доставки в конце."""
    lines = [line.strip() for line in (text or "").splitlines()]
    while lines and re.fullmatch(r"(?:\d{1,2}:\d{2}|прочитано|доставлено|отправлено)", lines[-1], re.I):
        lines.pop()
    return "\n".join(lines).strip()


def read_chat_history(page: Page, limit: int = 8) -> list[dict[str, str]]:
    """Читает последние сообщения открытого диалога в хронологическом порядке."""
    history: list[dict[str, str]] = []
    try:
        messages = page.locator("[data-marker='message']").all()
    except Exception:
        messages = []
    selected = messages[-limit:]
    for index, msg in enumerate(selected):
        role = _message_role(msg)
        # Dropping only an unknown final block would expose an older incoming
        # message as the latest and can cause an echo/repeated reply.
        if role is None:
            if index == len(selected) - 1:
                return []
            continue
        try:
            raw_text = msg.inner_text().strip()
            text = _clean_message_text(raw_text)
        except Exception:
            text = ""
        attachment = _message_attachment_kind(msg)
        if attachment == "photo":
            annotation = _PHOTO_ANNOTATION if role == "user" else "[Фото студии]"
            text = f"{text}\n{annotation}".strip()
        elif attachment and not text:
            text = _ATTACHMENT_ANNOTATION
        if not text:
            if index == len(selected) - 1:
                return []
            continue
        history.append({"role": role, "content": text})
    return history


def _send_chat_reply(page: Page, text: str) -> bool:
    """Вводит ответ в поле ввода и отправляет сообщение."""
    try:
        input_field = page.locator("[data-marker='reply/input']").first
        input_field.fill(text)
        time.sleep(1)
        input_field.press("Enter")
        try:
            send_btn = page.locator("[data-marker='reply/send']").first
            if send_btn.is_visible():
                send_btn.click()
        except Exception:
            pass
        time.sleep(2)
        return True
    except Exception as e:
        log.error(f"Failed to send reply: {e}")
        return False


def _return_to_chat_list(page: Page) -> None:
    """Возвращается в список диалогов, если открыт отдельный канал."""
    try:
        back_btn = page.locator("[data-marker='navigation/back']").first
        if back_btn.count() > 0 and back_btn.is_visible():
            back_btn.click()
            time.sleep(1)
            return
    except Exception:
        pass
    try:
        if "/channel/" in getattr(page, "url", ""):
            page.goto("https://www.avito.ru/profile/messenger", wait_until="domcontentloaded", timeout=15000)
            time.sleep(1)
    except Exception:
        pass


def _preview_is_ours(preview: str) -> bool:
    return preview.lstrip().lower().startswith(("вы:", "вы :"))


def _chat_is_stale(card_text: str, *, now: datetime | None = None) -> bool:
    """Skip chats older than two hours; fail closed when only a date is visible."""
    lines = [line.strip().lower() for line in (card_text or "").splitlines() if line.strip()]
    timestamps = [line for line in lines if _PREVIEW_TIME_RE.fullmatch(line)]
    if not timestamps:
        return False
    stamp = timestamps[-1]
    current = now or datetime.now()
    if (
        stamp in {"сегодня", "вчера"}
        or re.fullmatch(r"(?:пн|вт|ср|чт|пт|сб|вс)", stamp)
        or re.fullmatch(r"\d{1,2}\.\d{1,2}(?:\.\d{2,4})?", stamp)
    ):
        # Date-only labels carry no time, so their two-hour age cannot be verified.
        return True
    if re.fullmatch(r"\d{1,2}:\d{2}", stamp):
        hour, minute = map(int, stamp.split(":"))
        try:
            message_time = current.replace(hour=hour, minute=minute, second=0, microsecond=0)
        except ValueError:
            return False
        age_seconds = (current - message_time).total_seconds()
        if age_seconds < 0:
            return False
        return age_seconds > 2 * 60 * 60
    return False


def _message_attachment_kind(message) -> str | None:
    """Ищет вложения сообщения, исключая аватары, эмодзи и иконки интерфейса."""
    try:
        return message.evaluate(r"""root => {
            const photoSelector = [
                '[data-marker="message/image"]', '[data-marker="message/photo"]',
                '[data-marker="message-image"]', '[data-marker="message-photo"]',
                '[data-marker="message/attachment/image"]',
                '[data-marker="message/attachment/photo"]',
                '[data-testid="message-image"]', '[data-testid="message-photo"]',
                '[data-type="image"]', '[data-type="photo"]'
            ].join(',');
            const attachmentSelector = [
                '[data-marker="message/attachment"]', '[data-marker="message/file"]',
                '[data-marker="message-attachment"]', '[data-marker="message-file"]',
                '[data-testid="message-attachment"]', '[data-testid="message-file"]'
            ].join(',');
            const excluded = el => {
                for (let node = el; node; node = node.parentElement) {
                    const marker = ['class', 'data-marker', 'data-testid', 'alt', 'role', 'src']
                        .map(attr => node.getAttribute(attr) || '').join(' ');
                    if (/avatar|emoji|emoticon|smiley|icon|аватар|эмодзи|иконк/i.test(marker)) return true;
                    if (node === root) break;
                }
                return false;
            };
            const visible = el => el.getClientRects().length > 0 && !excluded(el);
            const candidates = [root, ...root.querySelectorAll(photoSelector)];
            if (candidates.some(el => el.matches(photoSelector) && visible(el))) return 'photo';
            // Unmarked images require a visible photo-sized rectangle AND source
            // dimensions, so a large CSS avatar/icon cannot masquerade as a photo.
            for (const img of root.querySelectorAll('img')) {
                if (!visible(img)) continue;
                const box = img.getBoundingClientRect();
                if (box.width >= 96 && box.height >= 96 &&
                    img.naturalWidth >= 128 && img.naturalHeight >= 128 &&
                    Math.max(box.width / box.height, box.height / box.width) <= 4 &&
                    !/\.svg(?:[?#]|$)/i.test(img.currentSrc || img.src || '')) return 'photo';
            }
            if ([root, ...root.querySelectorAll(attachmentSelector)]
                .some(el => el.matches(attachmentSelector) && visible(el))) return 'file';
            return null;
        }""")
    except Exception as exc:
        log.debug("Could not inspect message attachments: %s", exc)
        return None


def _latest_message_has_attachment(page: Page) -> bool:
    """Определяет наличие реального вложения в последнем сообщении."""
    try:
        messages = page.locator("[data-marker='message']").all()
        return bool(messages and _message_attachment_kind(messages[-1]))
    except Exception:
        return False


def _load_handover_chats() -> dict[str, Any]:
    try:
        data = json.loads(HANDOVER_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _chat_url(chat_key: str) -> str:
    """Нормализует ключ диалога в ссылку Авито без повторного префикса URL."""
    messenger = "https://www.avito.ru/profile/messenger"
    channel = chat_key.removeprefix("href:").strip()
    if not channel or chat_key.startswith(("auth:", "name:")):
        return messenger
    if channel.startswith(("https://", "http://", "//")):
        parsed = urlsplit(channel if not channel.startswith("//") else "https:" + channel)
        if parsed.hostname not in ("avito.ru", "www.avito.ru"):
            return messenger
        channel = parsed.path
    if channel.startswith("/profile/messenger"):
        return "https://www.avito.ru" + channel
    if re.fullmatch(r"[\w-]+", channel):
        return messenger + "/channel/" + channel
    return messenger


def _record_avito_alert(chat_key: str, name: str, text: str, *, deduplicate: bool = False) -> bool:
    chat_url = _chat_url(chat_key)
    # Гарантированная отправка по HTTP в локальную Кассу (127.0.0.1:8501)
    _send_kassa_http_alert(chat_key, name, text, chat_url)
    try:
        KASSA_DB.parent.mkdir(parents=True, exist_ok=True)
        with sqlite3.connect(str(KASSA_DB), timeout=10) as conn:
            conn.execute(
                "CREATE TABLE IF NOT EXISTS avito_alerts ("
                "id INTEGER PRIMARY KEY AUTOINCREMENT, created_at TEXT NOT NULL, "
                "client_name TEXT NOT NULL DEFAULT '', message_preview TEXT NOT NULL DEFAULT '', "
                "chat_url TEXT NOT NULL DEFAULT '', is_read INTEGER NOT NULL DEFAULT 0, chat_key TEXT NOT NULL DEFAULT '')"
            )
            columns = {row[1] for row in conn.execute("PRAGMA table_info(avito_alerts)")}
            for column, declaration in (
                ("client_name", "TEXT NOT NULL DEFAULT ''"),
                ("message_preview", "TEXT NOT NULL DEFAULT ''"),
                ("chat_url", "TEXT NOT NULL DEFAULT ''"),
                ("is_read", "INTEGER NOT NULL DEFAULT 0"),
                ("chat_key", "TEXT NOT NULL DEFAULT ''"),
            ):
                if column not in columns:
                    conn.execute(f"ALTER TABLE avito_alerts ADD COLUMN {column} {declaration}")
            if deduplicate and conn.execute(
                "SELECT 1 FROM avito_alerts WHERE chat_key=? AND is_read=0 LIMIT 1", (chat_key,)
            ).fetchone():
                return True
            conn.execute(
                "INSERT INTO avito_alerts(created_at,client_name,message_preview,chat_url,is_read,chat_key) VALUES(?,?,?,?,0,?)",
                (datetime.now().isoformat(timespec="seconds"), name, text[:500], chat_url, chat_key),
            )
        return True
    except (sqlite3.Error, OSError) as exc:
        log.error("Не удалось записать событие avito_alerts: %s", exc)
        return False


def _pause_for_handover(chat_key: str, name: str, text: str) -> None:
    paused = _load_handover_chats()
    paused[chat_key] = {"name": name, "message": text[:500], "paused_at": datetime.now().isoformat(timespec="seconds")}
    tmp = HANDOVER_FILE.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(paused, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(HANDOVER_FILE)
    _record_avito_alert(chat_key, name, text)


def _login_required(page: Page) -> bool:
    """Проверяет перенаправление на вход или видимую форму авторизации."""
    try:
        path = urlsplit(page.url).path.lower()
        if re.search(r"/(?:login|auth|signin)(?:/|$)", path):
            return True
        return bool(page.evaluate("""() => {
            const selectors = [
                '[data-marker="login-form"]', '[data-marker="login/form"]',
                '[data-marker="auth-form"]', 'form[action*="/login"]',
                'input[type="password"]', '[data-marker="header/login-button"]',
                '[data-marker="login-button"]'
            ];
            return selectors.some(selector => [...document.querySelectorAll(selector)]
                .some(el => el.getClientRects().length > 0));
        }"""))
    except Exception as exc:
        log.debug("Could not inspect login status: %s", exc)
        return False


def _check_login_loss(page: Page) -> bool:
    """Одна тревога на непрерывный разлогин, повторно после восстановления сессии."""
    global _auth_alert_active
    if _login_required(page):
        if not _auth_alert_active:
            _auth_alert_active = _record_avito_alert(
                _AUTH_ALERT_KEY, "Авито: требуется вход",
                "Сессия Авито завершилась. Войдите в аккаунт в браузере бота, чтобы возобновить ответы.",
                deduplicate=True,
            )
            log.warning("Avito login required; replies paused until login is restored")
        return True
    _auth_alert_active = False
    return False


def check_messages(page: Page, cfg: dict[str, Any]) -> None:
    """Проверяет новые сообщения и отвечает через bot_brain.ask_brain с 4 жёсткими фильтрами."""
    processed = load_processed()
    processed_changed = False
    try:
        # Переходим в раздел сообщений: wait_until="domcontentloaded", timeout=90000
        page.goto("https://www.avito.ru/profile/messenger", wait_until="domcontentloaded", timeout=90000)
        time.sleep(2)
        if _check_login_loss(page):
            return

        rows = find_chat_links(page, limit=7)
        log.info(f"Found {len(rows)} chat links")

        for idx, row in enumerate(rows[:5]):
            try:
                key, name, preview = chat_link_info(row)
                if not key:
                    log.info(f"Chat {idx+1}: no key (name={name!r}), skip")
                    continue

                # ФИЛЬТР 1: Пропускать «Поддержка Авито»
                if _SUPPORT_CHAT_RE.search(name or "") or _SUPPORT_CHAT_RE.search(preview or ""):
                    log.info(f"Chat {idx+1} ({name}): техподдержка Авито, skip (Фильтр 1)")
                    continue

                # A manager handover is permanent for this chat and takes priority over previews.
                if key in _load_handover_chats():
                    log.info(f"Chat {idx+1} ({name}): paused for manager handover, skip")
                    continue

                if _preview_is_ours(preview):
                    if _MANAGER_INTERVENTION_RE.search(preview):
                        _pause_for_handover(key, name, preview)
                        processed[key] = preview
                        processed_changed = True
                        save_processed(processed)
                        log.info(f"Chat {idx+1} ({name}): manager phone preview detected; handed over")
                        continue
                    log.info(f"Chat {idx+1} ({name}): last message is ours, skip")
                    continue
                if _chat_is_stale(row.inner_text()):
                    log.info(f"Chat {idx+1} ({name}): latest message is older than two hours, skip")
                    continue
                if processed.get(key) == preview:
                    log.info(f"Chat {idx+1} ({name}): already processed, skip")
                    continue

                try:
                    card_text = row.inner_text().strip()
                except Exception:
                    card_text = ""
                if not _OUR_LISTING_RE.search(card_text):
                    log.info(f"Chat {idx+1} ({name}): sidebar card is not our service listing, skip")
                    continue

                try:
                    row.click()
                    time.sleep(2)
                    if _check_login_loss(page):
                        return

                    # ФИЛЬТР 2: Проверять отсутствие кнопки/ссылки «Купить», «Купить с доставкой»
                    # и системных плашек «можно заказать с Авито Доставкой»
                    if _is_delivery_or_foreign_listing(page):
                        log.info(f"Chat {idx+1} ({name}): обнаружена доставка/кнопка Купить (чужое объявление), skip (Фильтр 2)")
                        continue

                    is_our_listing, listing_reason = _chat_has_our_listing(page, card_text)
                    if not is_our_listing:
                        log.info(f"Chat {idx+1} ({name}): non-studio listing, skip: {listing_reason}")
                        continue

                    # Allow rapid consecutive client messages to settle into one turn.
                    time.sleep(4)
                    history = read_chat_history(page, limit=8)
                    if not history:
                        log.warning(f"Chat {idx+1}: no messages found")
                        continue

                    # ФИЛЬТР 3: Проверять, что последнее сообщение написано именно клиентом (role == 'user'),
                    # а не менеджером студии и не системным блоком
                    last_msg = history[-1]
                    if last_msg.get("role") != "user":
                        last_text = last_msg.get("content") or ""
                        if _MANAGER_INTERVENTION_RE.search(last_text):
                            _pause_for_handover(key, name, last_text)
                            log.info(f"Chat {idx+1} ({name}): manager intervention detected in history; handed over and paused")
                        else:
                            log.info(f"Chat {idx+1}: last message role is {last_msg.get('role')} (not user), skip (Фильтр 3)")
                        continue

                    last_content = (last_msg.get("content") or "").strip()
                    if not last_content:
                        log.info(f"Chat {idx+1}: empty user message content, skip (Фильтр 3)")
                        continue

                    # Системные события оформления заказов/доставки
                    if re.search(r"заказ\s+оформлен|товар\s+отправлен|авито\s+доставк|вы\s+оформили\s+заказ|посылка", last_content, re.I):
                        log.info(f"Chat {idx+1}: last message is system delivery event, skip (Фильтр 3)")
                        continue

                    log.info(f"Chat {idx+1}: Incoming client message: {last_content[:100]}")

                    has_photo = _PHOTO_ANNOTATION in last_content
                    plain_content = last_content.replace(_PHOTO_ANNOTATION, "").strip()
                    if has_photo and plain_content:
                        _record_avito_alert(key, name, last_content)

                    # Фото с текстом передаём в brain с пометкой; фото без текста
                    # и отдельные файлы по-прежнему требуют оценки мастера.
                    if not plain_content or last_content == _ATTACHMENT_ANNOTATION:
                        response = "Фото получили, спасибо! Передал мастеру на оценку — скоро вернёмся с точным расчётом"
                        _send_chat_reply(page, response)
                        processed[key] = preview
                        processed_changed = True
                        save_processed(processed)
                        _pause_for_handover(key, name, last_content)
                        log.info(f"Chat {idx+1} ({name}): attachment confirmed; handed over and paused")
                        continue

                    booking_request = _is_booking_or_contact_request(last_content)

                    # Генерация ответа через bot_brain.ask_brain
                    live_cfg = load_config()
                    generated = ask_brain(history, live_cfg)
                    if not generated or not generated.strip():
                        log.error(f"Chat {idx+1} ({name}): bot_brain returned empty reply; skip for human")
                        if booking_request:
                            _pause_for_handover(key, name, last_content)
                            processed[key] = preview
                            processed_changed = True
                            save_processed(processed)
                            log.info(f"Chat {idx+1} ({name}): booking request handed over and paused")
                        continue

                    response = sanitize_for_avito(generated)
                    if not response or not response.strip():
                        log.error(f"Chat {idx+1} ({name}): reply became empty after sanitize; skip for human")
                        if booking_request:
                            _pause_for_handover(key, name, last_content)
                            processed[key] = preview
                            processed_changed = True
                            save_processed(processed)
                            log.info(f"Chat {idx+1} ({name}): booking request handed over and paused")
                        continue

                    log.info(f"Chat {idx+1}: Generated response: {response[:100]}")

                    # Отправка ответа
                    _send_chat_reply(page, response)

                    processed[key] = preview
                    processed_changed = True
                    save_processed(processed)
                    if booking_request:
                        _pause_for_handover(key, name, last_content)
                        log.info(f"Chat {idx+1} ({name}): booking request handled; handed over and paused")

                    log.info(f"Chat {idx+1}: Response sent successfully")
                finally:
                    if "/channel/" in getattr(page, "url", ""):
                        _return_to_chat_list(page)

            except Exception as e:
                log.error(f"Chat {idx+1}: Error processing: {e}")
                continue

    except Exception as e:
        log.error(f"Error checking messages: {e}")
    finally:
        if processed_changed:
            save_processed(processed)


def run_bot(headless: bool = False) -> None:
    """Запускает единственный экземпляр, удерживая ОС-блокировку до остановки."""
    try:
        lock = acquire_pid_lock(PID_FILE)
    except OSError as exc:
        log.error("Cannot acquire Avito PID lock: %s", exc)
        return
    if lock is None:
        log.warning("Avito bot is already running; second instance exits")
        return
    with lock:
        _run_bot(headless=headless)


def _run_bot(headless: bool = False) -> None:
    """Запускает бот в persistent context с интервалом 12 секунд (Фильтр 4)."""
    if not _PLAYWRIGHT_OK:
        log.error("playwright не установлен. Установите: pip install playwright && playwright install chromium")
        return
    cfg = load_config()
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)

    log.info("Starting Avito bot...")
    log.info(f"Profile directory: {PROFILE_DIR}")

    with sync_playwright() as p:
        try:
            context = p.chromium.launch_persistent_context(
                str(PROFILE_DIR),
                headless=headless,
                args=[
                    "--disable-blink-features=AutomationControlled",
                    "--disable-dev-shm-usage",
                ],
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
            )

            page = context.pages[0] if context.pages else context.new_page()
            page.set_viewport_size({"width": 1280, "height": 720})

            # Загрузка страницы: wait_until="domcontentloaded", таймаут 90000 мс
            page.goto("https://www.avito.ru", wait_until="domcontentloaded", timeout=90000)
            time.sleep(3)

            if _check_login_loss(page):
                log.warning("Not logged in. Please log in manually in the opened browser window.")
                log.warning("The bot will wait 60 seconds for you to log in...")
                time.sleep(60)
                page.reload(wait_until="domcontentloaded", timeout=90000)

            log.info("Bot is now running. Monitoring messages with 12s interval...")

            iteration = 0
            while True:
                iteration += 1
                log.info(f"=== Iteration {iteration} at {datetime.now().strftime('%H:%M:%S')} ===")

                try:
                    check_messages(page, cfg)
                except Exception as e:
                    log.error(f"Error in iteration {iteration}: {e}")

                # ФИЛЬТР 4: Интервал цикла проверки — 12 секунд
                time.sleep(12)

        except KeyboardInterrupt:
            log.info("Bot stopped by user (Ctrl+C)")
        except Exception as e:
            log.error(f"Fatal error: {e}")
        finally:
            try:
                context.close()
            except Exception:
                pass


def main() -> None:
    """Точка входа."""
    import argparse
    parser = argparse.ArgumentParser(description="Avito auto-responder bot")
    parser.add_argument("--headless", action="store_true", help="Run in headless mode")
    args = parser.parse_args()

    run_bot(headless=args.headless)


if __name__ == "__main__":
    main()
