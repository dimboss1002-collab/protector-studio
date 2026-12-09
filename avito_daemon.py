"""Авито-бот для студии PROTECTOR.

Локальный автоответчик на сообщения Авито с использованием Нейрозала (DeepSeek v4.1).
Запускается в фоновом режиме через Playwright persistent context — сессия сохраняется,
логин однократный, дальше работает автоматически до разлогина.

Функции:
 1. Запуск в persistent браузере (папка avito_profile)
 2. Автоматическая авторизация при первом запуске
 3. Мониторинг новых сообщений каждые 60 секунд
 4. Генерация ответов через Нейрозал по прайсу и инструкции
 5. Отправка уведомлений в Telegram при разлогине
"""
from __future__ import annotations

import json
import logging
import re
import sqlite3
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import requests

try:  # playwright нужен только демону; Касса импортирует модуль без него
    from playwright.sync_api import sync_playwright, Page, BrowserContext
    _PLAYWRIGHT_OK = True
except Exception:  # noqa: BLE001
    sync_playwright = None
    Page = Any  # type: ignore[assignment]
    BrowserContext = Any  # type: ignore[assignment]
    _PLAYWRIGHT_OK = False

APP_DIR = Path(__file__).resolve().parent
CONFIG_FILE = APP_DIR / "kassa_desktop" / "config.json"
PROFILE_DIR = APP_DIR / "avito_profile"
PRICE_FILE = APP_DIR / "pricelist.txt"
PROCESSED_FILE = APP_DIR / "processed_avito_chats.json"
HANDOVER_FILE = APP_DIR / "handover_chats.json"
KASSA_DB = APP_DIR / "kassa_desktop" / "kassa.db"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(APP_DIR / "avito_bot.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ]
)
log = logging.getLogger("avito_bot")


def load_config() -> dict[str, Any]:
    """Загружает конфигурацию из config.json."""
    if not CONFIG_FILE.exists():
        log.warning(f"Config file not found: {CONFIG_FILE}")
        return {}
    try:
        return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception as e:
        log.error(f"Error loading config: {e}")
        return {}


def get_pricelist() -> str:
    """Возвращает прайс-лист для контекста LLM."""
    if PRICE_FILE.exists():
        return PRICE_FILE.read_text(encoding="utf-8")
    return """
Прайс студии PROTECTOR (Чебоксары):
- Покраска дисков R13-15: от 2500 ₽/шт
- Покраска дисков R16-17: от 3000 ₽/шт
- Покраска дисков R18+: от 3500 ₽/шт
- Пескоструй/подготовка: от 500 ₽/шт
- Проточка дисков: от 800 ₽/шт
- Правка литых дисков: от 1500 ₽/шт
- Сварка: от 1000 ₽/шт
- Шиномонтаж R13-15: от 150 ₽/колесо
- Шиномонтаж R16-18: от 200 ₽/колесо
- Шиномонтаж R19+: от 250 ₽/колесо

Адрес: г. Чебоксары, Мясокомбинатский проезд, 14к1 (ежедневно 09:00–20:00)
Гарантия: 2 года
"""


def _llm_settings(cfg: dict[str, Any]) -> dict[str, str]:
    """Ключ/URL/модель Нейрозала: kassa_desktop/config.json -> tg_bot/telegram_calc_config.json -> config.json.

    Файлы перечитываются на каждый запрос, поэтому новый ключ из интерфейса
    Кассы подхватывается сразу — без перезапуска Авито- и Telegram-бота.
    """
    merged: dict[str, tuple[float, str]] = {}
    for path in (
        CONFIG_FILE,
        APP_DIR / "tg_bot" / "telegram_calc_config.json",
        APP_DIR / "config.json",
    ):
        try:
            data = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
            mtime = path.stat().st_mtime
        except (OSError, ValueError):
            continue
        found: dict[str, str] = {}
        for key, names in (
            ("api_key", ("neuro_api_key", "llm_api_key", "neurozal_api_key")),
            ("base_url", ("neuro_base_url", "llm_base_url", "neurozal_base_url")),
            ("model", ("neuro_model", "llm_model", "neurozal_model")),
        ):
            for name in names:
                value = data.get(name)
                if key not in found and isinstance(value, str) and value.strip():
                    found[key] = value.strip()
        ai = data.get("ai") if isinstance(data.get("ai"), dict) else {}
        provider = (ai.get("providers") or {}).get("neurozal") or {}
        for key, name in (("api_key", "api_key"), ("base_url", "base_url"), ("model", "model")):
            value = provider.get(name) if isinstance(provider, dict) else None
            if key not in found and isinstance(value, str) and value.strip():
                found[key] = value.strip()
        # Побеждает файл, изменённый последним (ключ из интерфейса Кассы — сразу в работу)
        for key, value in found.items():
            if key not in merged or mtime > merged[key][0]:
                merged[key] = (mtime, value)
    for key, name in (("api_key", "neuro_api_key"), ("base_url", "neuro_base_url"), ("model", "neuro_model")):
        value = cfg.get(name)
        if key not in merged and isinstance(value, str) and value.strip():
            merged[key] = (0.0, value.strip())
    model = merged.get("model", (0.0, ""))[1].strip().lower()
    if not model or model in ("deepseek-v4.1-flash", "deepseek-v4.1-flash-1017"):
        model = "deepseek-v4.1-flash"
    return {
        "api_key": merged.get("api_key", (0.0, ""))[1],
        "base_url": merged.get("base_url", (0.0, "https://api.neurozal.ru/v1"))[1] or "https://api.neurozal.ru/v1",
        "model": model,
    }


_RU_RE = re.compile(r"[А-Яа-яЁё]")
_LAT_RE = re.compile(r"[A-Za-z]")
_MARK_RE = re.compile(
    r"(?:let'?s\s+craft|final\s+answer|draft(?:\s+answer)?|answer\s*:|готовый\s+ответ|ответ\s+клиенту)\s*[:\-—]",
    re.I,
)


def clean_llm_text(text: str) -> str:
    """Убирает reasoning-теги и англоязычные черновики, оставляя только ответ на русском."""
    t = (text or "").strip()
    if not t:
        return ""
    t = re.sub(r"<\s*/?\s*(?:think|thinking|reasoning)\b[^>]*>", " ", t, flags=re.I)
    t = re.sub(r"<\s*(?:think|thinking|reasoning)\b[^>]*>.*$", " ", t, flags=re.I | re.S)
    marks = list(_MARK_RE.finditer(t))
    if marks:
        t = t[marks[-1].end():]
    t = t.lstrip(" \n:—-\"«'")
    if _RU_RE.search(t) and _LAT_RE.search(t):
        for i, ch in enumerate(t):
            if _RU_RE.match(ch) and (i == 0 or t[i - 1] in " \n.!?:;—-»\"'("):
                head, tail = t[:i], t[i:]
                if len(_RU_RE.findall(head)) <= len(_LAT_RE.findall(head)) // 4 \
                        and len(_RU_RE.findall(tail)) >= 2 * len(_LAT_RE.findall(tail)):
                    t = tail
                    break
    t = re.sub(r"[ \t]{2,}", " ", t)
    return re.sub(r"\n{3,}", "\n\n", t).strip()


# Фильтр правил Авито: телефон, мессенджеры и внешние ссылки в чат попадать не должны
_PHONE_RE = re.compile(
    r"(?<!\d)(?:\+7|8)[\s\-()]*\d{3,4}[\s\-()]*\d{2,3}[\s\-()]*\d{2}[\s\-()]*\d{2}(?!\d)"
    r"|(?<!\d)\d{10,11}(?!\d)"
)
_MESSENGER_RE = re.compile(
    r"\b(?:telegram\w*|телеграм\w*|whats?\s?app\w*|ватсап\w*|вотсап\w*|whatsapp\w*"
    r"|viber|вайбер\w*|skype|скайп\w*|tg|вк|vk|вконтакте)\b",
    re.I,
)
_LINK_RE = re.compile(
    r"(?:https?://|www\.)\S+|\b(?:wa\.me|t\.me|vk\.me|telegram\.me|api\.whatsapp\.com)\S*",
    re.I,
)


def sanitize_for_avito(text: str) -> str:
    """Вырезает телефоны, мессенджеры и ссылки — защита профиля от блокировки за увод сделки."""
    t = (text or "").strip()
    if not t:
        return ""
    t = _LINK_RE.sub(" ", t)
    t = _MESSENGER_RE.sub(" ", t)
    t = _PHONE_RE.sub(" ", t)
    # чистим следы вырезания: пустые скобки, висящая пунктуация, лишние пробелы
    t = re.sub(r"\(\s*\)|\[\s*\]", " ", t)
    t = re.sub(r"[ \t]{2,}", " ", t)
    t = re.sub(r"\s+([,.;:!?])", r"\1", t)
    t = re.sub(r"([,;:])(?:\s*[,;:])+", r"\1", t)
    t = re.sub(r"[—–-]\s*(?=[.!?]|$)", "", t)
    t = re.sub(r"\n{3,}", "\n\n", t).strip(" ,;:-—\n")
    # убираем строки-подписи без значения, оставшиеся после вырезания номера
    t = re.sub(r"(?im)^[ \t]*(?:телефон|тел\.?|контакт\w*|whatsapp|telegram)\s*:?[ \t]*$", "", t)
    t = re.sub(r"\n{3,}", "\n\n", t).strip()
    if len(re.findall(r"[А-Яа-яЁёA-Za-z]", t)) < 10:
        return ""
    return t


def _post_neurozal(url: str, headers: dict, payload: dict):
    """Чистый POST в Нейрозал: только стандартные поля (model, messages, temperature, max_tokens)."""
    return requests.post(url, headers=headers, json=payload, timeout=90)


def generate_avito_reply(messages_history: list[dict], config: dict) -> str:
    """Единая функция генерации ответа Авито-консультанта.

    messages_history — список реплик диалога в хронологическом порядке:
        [{"role": "user" | "assistant", "content": "..."}, ...]
    config — словарь настроек (ключи neuro_api_key / neuro_base_url / neuro_model и т.п.).

    Используется и демоном (avito_daemon.py), и вкладкой «Песочница Авито» в Кассе.
    """
    cfg = config or {}
    settings = _llm_settings(cfg)
    api_key = settings["api_key"]
    model = settings["model"]
    base_url = settings["base_url"]
    if not api_key:
        log.error("Neurozal API key not found in kassa_desktop/config.json or tg_bot/telegram_calc_config.json; skipping auto-reply")
        return ""

    # Нормализуем историю: только user/assistant, непустые реплики, последние 12
    history: list[dict[str, str]] = []
    for item in (messages_history or []):
        if not isinstance(item, dict):
            continue
        role = str(item.get("role") or "").strip().lower()
        content = str(item.get("content") or "").strip()
        if role in ("user", "assistant") and content:
            history.append({"role": role, "content": content})
    history = history[-12:]
    if not history:
        history = [{"role": "user", "content": "Здравствуйте"}]

    pricelist = sanitize_for_avito(get_pricelist())
    system_prompt = f"""Выдавай ТОЛЬКО готовый ответ клиенту на русском языке (2–5 предложений). Категорически запрещено писать рассуждения, черновики и английский текст.
Ты — менеджер студии покраски дисков PROTECTOR (Чебоксары).
Отвечай вежливо, профессионально, кратко. Используй наш прайс-лист ниже.
Всегда указывай цены в рублях и адрес при запросе.

СЦЕНАРИЙ КОНСУЛЬТАНТА:
1. СНАЧАЛА проверь ВСЮ историю диалога на наличие диаметра (R) — не только последнее сообщение клиента.
2. Если R указан, сразу назови цену из прайса именно за требуемую услугу и количество дисков; если спросили о покраске — назови стоимость комплекта/штук с составом и гарантией 2 года. Уточни недостающие параметры только по существу.
3. Если диаметр неизвестен, уточни его и необходимые работы. Не называй цену наугад. Фото можно предложить для более точной оценки, но не требуй его в первом ответе и не делай условием консультации.
4. На вопросы о проточке/керамике/правке/сварке отвечай по прайсу; при нехватке данных уточни только необходимое.

{pricelist}

ПРАВИЛА АВИТО (нарушать нельзя — за это блокируют профиль):
- НИКОГДА не пиши номер телефона и любые цифровые комбинации, похожие на телефонный номер.
- НИКОГДА не упоминай WhatsApp, Telegram, Viber, мессенджеры, соцсети, e-mail и внешние ссылки.
- Не предлагай «связаться напрямую», «написать в мессенджер» или перейти на другой сайт.
- Общение только в этом чате Авито.

Не проси фото в первом сообщении. Проси фото только если нужно оценить повреждения (бордюрка, трещины, коррозия) или подтвердить финальный расчёт. Если клиенту удобнее, предложи осмотр по адресу: г. Чебоксары, Мясокомбинатский проезд, 14к1, ежедневно с 09:00 до 20:00, либо кнопку «Позвонить» в объявлении Авито.

Если клиент интересуется услугой, которой нет в прайсе — вежливо скажи, что уточнишь и ответишь здесь же в чате.
"""

    messages = [{"role": "system", "content": system_prompt}, *history]
    try:
        resp = _post_neurozal(
            f"{base_url}/chat/completions",
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
            },
            payload={
                "model": model,
                "messages": messages,
                "temperature": 0.7,
                "max_tokens": 2000,
            },
        )
        if resp.status_code != 200:
            log.error(f"Neurozal HTTP {resp.status_code}: {resp.text[:300]}")
        resp.raise_for_status()
        data = resp.json()
        message = (data.get("choices") or [{}])[0].get("message") or {}
        # строго content: reasoning_content — внутренние черновики модели
        answer = clean_llm_text(message.get("content") or "")
        if not answer:
            log.error("Neurozal returned empty content; skipping auto-reply")
            return ""
        return answer
    except Exception as e:
        log.error(f"Neurozal API error; skipping auto-reply: {e}")
        return ""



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
_SUPPORT_CHAT_RE = re.compile(r"поддержк\w*\s+авито", re.I)
_OUR_LISTING_RE = re.compile(r"диск|покраск|проточк|шиномонтаж|правк|сварк|ремонт\s+литых|кол[её]с|резин|пескостру", re.I)
_OWN_MARKERS = ("out", "own", "mine", "self", "sent", "outgoing")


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


def _chat_has_our_listing(page: Page, card_text: str) -> tuple[bool, str]:
    """Require service words in the sidebar card and attached listing header."""
    if not _OUR_LISTING_RE.search(card_text):
        return False, "sidebar card has no PROTECTOR service keywords"

    # Collect visible attached-item header/card candidates from the open conversation.
    # Exclude message bubbles and the left-side chat links so client text cannot satisfy this check.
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


def _message_role(el) -> str:
    """Эвристика: определяет, наше сообщение ('assistant') или клиента ('user')."""
    try:
        attrs = " ".join(filter(None, [
            el.get_attribute("data-marker") or "",
            el.get_attribute("class") or "",
            el.get_attribute("data-direction") or "",
        ])).lower()
    except Exception:
        attrs = ""
    if any(m in attrs for m in _OWN_MARKERS):
        return "assistant"
    try:
        parent = el.locator("xpath=..").first
        parent_attrs = " ".join(filter(None, [
            parent.get_attribute("data-marker") or "",
            parent.get_attribute("class") or "",
        ])).lower()
        if any(m in parent_attrs for m in _OWN_MARKERS):
            return "assistant"
    except Exception:
        pass
    return "user"


def read_chat_history(page: Page, limit: int = 8) -> list[dict[str, str]]:
    """Читает последние сообщения открытого диалога в хронологическом порядке.

    Возвращает [{"role": "user" | "assistant", "content": str}, ...] —
    клиентские реплики (role=user) и ответы студии (role=assistant).
    """
    history: list[dict[str, str]] = []
    try:
        messages = page.locator("[data-marker='message']").all()
    except Exception:
        messages = []
    selected = messages[-limit:]
    for index, msg in enumerate(selected):
        try:
            text = msg.inner_text().strip()
        except Exception:
            text = ""
        if not text and index == len(selected) - 1 and _latest_message_has_attachment(page):
            text = "[Вложение]"
        if not text:
            continue
        history.append({"role": _message_role(msg), "content": text})
    return history


def _preview_is_ours(preview: str) -> bool:
    return preview.lstrip().lower().startswith(("вы:", "вы :"))


def _latest_message_has_attachment(page: Page) -> bool:
    """Detect image/file attachments within the latest message, not chat avatars."""
    try:
        messages = page.locator("[data-marker='message']").all()
        if not messages:
            return False
        latest = messages[-1]
        for selector in (
            "[data-marker*='image']", "[data-marker*='file']", "[data-marker*='attachment']",
            "img", "a[href*='image']", "a[href*='file']", "[class*='attachment']",
            "[class*='image']", "[class*='file']",
        ):
            try:
                if latest.locator(selector).count() > 0:
                    return True
            except Exception:
                continue
        for attr in ("data-marker", "class", "data-type", "data-testid"):
            try:
                value = latest.get_attribute(attr) or ""
            except Exception:
                value = ""
            if re.search(r"attach|image|photo|picture|file|изображ|фото|влож", value, re.I):
                return True
    except Exception:
        pass
    return False


def _load_handover_chats() -> dict[str, Any]:
    try:
        data = json.loads(HANDOVER_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _record_avito_alert(chat_key: str, name: str, text: str) -> None:
    try:
        KASSA_DB.parent.mkdir(parents=True, exist_ok=True)
        with sqlite3.connect(str(KASSA_DB), timeout=10) as conn:
            conn.execute(
                "CREATE TABLE IF NOT EXISTS avito_alerts ("
                "id INTEGER PRIMARY KEY AUTOINCREMENT, created_at TEXT NOT NULL, "
                "client_name TEXT NOT NULL DEFAULT '', message_preview TEXT NOT NULL DEFAULT '', "
                "chat_url TEXT NOT NULL DEFAULT '', is_read INTEGER NOT NULL DEFAULT 0, chat_key TEXT DEFAULT '')"
            )
            columns = {row[1] for row in conn.execute("PRAGMA table_info(avito_alerts)")}
            for column, declaration in (("client_name", "TEXT NOT NULL DEFAULT ''"), ("message_preview", "TEXT NOT NULL DEFAULT ''"), ("chat_url", "TEXT NOT NULL DEFAULT ''"), ("is_read", "INTEGER NOT NULL DEFAULT 0"), ("chat_key", "TEXT DEFAULT ''")):
                if column not in columns:
                    conn.execute(f"ALTER TABLE avito_alerts ADD COLUMN {column} {declaration}")
            channel = chat_key.removeprefix("href:")
            if not channel.startswith("/"):
                channel = "/profile/messenger/channel/" + channel
            conn.execute("INSERT INTO avito_alerts(created_at,client_name,message_preview,chat_url,is_read,chat_key) VALUES(?,?,?,?,0,?)", (datetime.now().isoformat(timespec="seconds"), name, text[:500], "https://www.avito.ru" + channel, chat_key))
    except sqlite3.Error as exc:
        log.error("Не удалось записать событие avito_alerts: %s", exc)


def _pause_for_handover(chat_key: str, name: str, text: str) -> None:
    paused = _load_handover_chats()
    paused[chat_key] = {"name": name, "message": text[:500], "paused_at": datetime.now().isoformat(timespec="seconds")}
    tmp = HANDOVER_FILE.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(paused, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(HANDOVER_FILE)
    _record_avito_alert(chat_key, name, text)


def check_messages(page: Page, cfg: dict[str, Any]) -> None:
    """Проверяет новые сообщения и отвечает через Нейрозал.

    Состояние обработанных чатов хранится в processed_avito_chats.json
    ({chat_key: текст превью последнего обработанного входящего}), поэтому
    бот не отвечает повторно на одно и то же сообщение после перезапуска.
    """
    processed = load_processed()
    processed_changed = False
    try:
        # Переходим в раздел сообщений
        page.goto("https://www.avito.ru/profile/messenger", wait_until="domcontentloaded", timeout=60000)
        time.sleep(3)

        # Берём верхние чаты из списка и отбираем те, где последнее сообщение — не наше
        rows = find_chat_links(page, limit=7)
        log.info(f"Found {len(rows)} chat links")

        for idx, row in enumerate(rows[:5]):  # Обрабатываем до 5 чатов за раз
            try:
                key, name, preview = chat_link_info(row)
                if not key:
                    log.info(f"Chat {idx+1}: no key (name={name!r}), skip")
                    continue
                if _SUPPORT_CHAT_RE.search(name or ""):
                    log.info(f"Chat {idx+1} ({name}): техподдержка Авито, skip")
                    continue
                if _preview_is_ours(preview):
                    log.info(f"Chat {idx+1} ({name}): last message is ours, skip")
                    continue
                if processed.get(key) == preview:
                    log.info(f"Chat {idx+1} ({name}): already processed, skip")
                    continue
                if key in _load_handover_chats():
                    log.info(f"Chat {idx+1} ({name}): paused for manager handover, skip")
                    continue

                try:
                    card_text = row.inner_text().strip()
                except Exception:
                    card_text = ""
                if not _OUR_LISTING_RE.search(card_text):
                    log.info(f"Chat {idx+1} ({name}): sidebar card is not our service listing, skip")
                    continue

                row.click()
                time.sleep(2)

                is_our_listing, listing_reason = _chat_has_our_listing(page, card_text)
                if not is_our_listing:
                    log.info(f"Chat {idx+1} ({name}): non-studio listing, skip: {listing_reason}")
                    continue

                # Читаем последние 6–8 сообщений диалога (клиент + наши ответы)
                history = read_chat_history(page, limit=8)
                if not history:
                    log.warning(f"Chat {idx+1}: no messages found")
                    continue
                if history[-1]["role"] == "assistant":
                    log.info(f"Chat {idx+1}: last message in dialog is ours, skip")
                    continue

                log.info(f"Chat {idx+1}: Incoming message: {history[-1]['content'][:100]}")

                # Вложение последнего сообщения — фото/файл для оценки: подтверждаем получение
                # и передаём диалог живому приёмщику, не отвечая на него автоматикой дальше.
                if _latest_message_has_attachment(page):
                    response = "Фото получили, спасибо! Передал мастеру на оценку — скоро вернёмся с точным расчётом"
                    input_field = page.locator("[data-marker='reply/input']").first
                    input_field.fill(response)
                    time.sleep(1)
                    input_field.press("Enter")
                    time.sleep(2)
                    processed[key] = preview
                    processed_changed = True
                    save_processed(processed)
                    _pause_for_handover(key, name, history[-1]["content"])
                    log.info(f"Chat {idx+1} ({name}): attachment confirmed; handed over and paused")
                    continue

                # Запрос записи передаём менеджеру уведомлением, сохраняя обычный автоответ.
                booking_request = bool(re.search(r"запис\w*|записаться|запишите|приехать|приезжать|свободн\w* (?:время|окно)", history[-1]["content"], re.I))
                # Генерируем ответ через Нейрозал с учётом всей цепочки диалога
                generated = generate_avito_reply(history, cfg)
                if not generated or not generated.strip():
                    log.error(f"Chat {idx+1} ({name}): NeuroZal failed or returned empty reply; skip for human")
                    continue
                response = sanitize_for_avito(generated)
                if not response or not response.strip():
                    log.error(f"Chat {idx+1} ({name}): reply became empty after safety filtering; skip for human")
                    continue
                log.info(f"Chat {idx+1}: Generated response: {response[:100]}")

                # Вводим ответ и отправляем по Enter
                input_field = page.locator("[data-marker='reply/input']").first
                input_field.fill(response)
                time.sleep(1)
                input_field.press("Enter")
                time.sleep(2)

                processed[key] = preview
                processed_changed = True
                save_processed(processed)
                if booking_request:
                    _record_avito_alert(key, name, history[-1]["content"])

                log.info(f"Chat {idx+1}: Response sent successfully")

            except Exception as e:
                log.error(f"Chat {idx+1}: Error processing: {e}")
                continue

    except Exception as e:
        log.error(f"Error checking messages: {e}")
    finally:
        if processed_changed:
            save_processed(processed)


def run_bot(headless: bool = False) -> None:
    """Запускает бот в persistent context."""
    if not _PLAYWRIGHT_OK:
        log.error("playwright не установлен. Установите: pip install playwright && playwright install chromium")
        return
    cfg = load_config()
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    
    log.info("Starting Avito bot...")
    log.info(f"Profile directory: {PROFILE_DIR}")
    
    with sync_playwright() as p:
        try:
            # Запускаем в persistent context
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
            
            # Проверяем авторизацию
            page.goto("https://www.avito.ru", timeout=60000)
            time.sleep(3)
            
            # Если не залогинены — сообщаем
            if "войти" in page.content().lower() or "вход" in page.url.lower():
                log.warning("Not logged in. Please log in manually in the opened browser window.")
                log.warning("The bot will wait 60 seconds for you to log in...")
                time.sleep(60)
                page.reload()
            
            log.info("Bot is now running. Monitoring messages...")
            
            # Основной цикл
            iteration = 0
            while True:
                iteration += 1
                log.info(f"=== Iteration {iteration} at {datetime.now().strftime('%H:%M:%S')} ===")
                
                try:
                    check_messages(page, cfg)
                except Exception as e:
                    log.error(f"Error in iteration {iteration}: {e}")
                
                # Пауза между проверками
                log.info("Waiting 60 seconds before next check...")
                time.sleep(60)
                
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
