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
from pathlib import Path
from typing import Any

from bot_brain import ask_brain, sanitize_for_avito, clean_llm_text, get_pricelist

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

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(APP_DIR / "avito_bot.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger("avito_bot")


def load_config() -> dict[str, Any]:
    """Загружает конфигурацию строго из C:\\agents\\protector-studio\\config.json."""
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


def _message_role(el) -> str:
    """Эвристика: определяет, наше сообщение ('assistant'), клиента ('user') или системное ('system')."""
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
        if "system" in parent_attrs or "service" in parent_attrs:
            return "system"
    except Exception:
        pass
    if "system" in attrs or "service" in attrs:
        return "system"
    return "user"


def read_chat_history(page: Page, limit: int = 8) -> list[dict[str, str]]:
    """Читает последние сообщения открытого диалога в хронологическом порядке."""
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
        role = _message_role(msg)
        history.append({"role": role, "content": text})
    return history


def _preview_is_ours(preview: str) -> bool:
    return preview.lstrip().lower().startswith(("вы:", "вы :"))


def _latest_message_has_attachment(page: Page) -> bool:
    """Определяет наличие вложений в последнем сообщении."""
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
            for column, declaration in (
                ("client_name", "TEXT NOT NULL DEFAULT ''"),
                ("message_preview", "TEXT NOT NULL DEFAULT ''"),
                ("chat_url", "TEXT NOT NULL DEFAULT ''"),
                ("is_read", "INTEGER NOT NULL DEFAULT 0"),
                ("chat_key", "TEXT DEFAULT ''"),
            ):
                if column not in columns:
                    conn.execute(f"ALTER TABLE avito_alerts ADD COLUMN {column} {declaration}")
            channel = chat_key.removeprefix("href:")
            if not channel.startswith("/"):
                channel = "/profile/messenger/channel/" + channel
            conn.execute(
                "INSERT INTO avito_alerts(created_at,client_name,message_preview,chat_url,is_read,chat_key) VALUES(?,?,?,?,0,?)",
                (datetime.now().isoformat(timespec="seconds"), name, text[:500], "https://www.avito.ru" + channel, chat_key),
            )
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
    """Проверяет новые сообщения и отвечает через bot_brain.ask_brain с 4 жёсткими фильтрами."""
    processed = load_processed()
    processed_changed = False
    try:
        # Переходим в раздел сообщений: wait_until="domcontentloaded", timeout=90000
        page.goto("https://www.avito.ru/profile/messenger", wait_until="domcontentloaded", timeout=90000)
        time.sleep(2)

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

                # ФИЛЬТР 2: Проверять отсутствие кнопки/ссылки «Купить», «Купить с доставкой»
                # и системных плашек «можно заказать с Авито Доставкой»
                if _is_delivery_or_foreign_listing(page):
                    log.info(f"Chat {idx+1} ({name}): обнаружена доставка/кнопка Купить (чужое объявление), skip (Фильтр 2)")
                    continue

                is_our_listing, listing_reason = _chat_has_our_listing(page, card_text)
                if not is_our_listing:
                    log.info(f"Chat {idx+1} ({name}): non-studio listing, skip: {listing_reason}")
                    continue

                # Читаем историю диалога
                history = read_chat_history(page, limit=8)
                if not history:
                    log.warning(f"Chat {idx+1}: no messages found")
                    continue

                # ФИЛЬТР 3: Проверять, что последнее сообщение написано именно клиентом (role == 'user'),
                # а не менеджером студии и не системным блоком
                last_msg = history[-1]
                if last_msg.get("role") != "user":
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

                # Вложение последнего сообщения — фото/файл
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
                    _pause_for_handover(key, name, last_content)
                    log.info(f"Chat {idx+1} ({name}): attachment confirmed; handed over and paused")
                    continue

                booking_request = bool(re.search(r"запис\w*|записаться|запишите|приехать|приезжать|свободн\w* (?:время|окно)", last_content, re.I))

                # Генерация ответа через bot_brain.ask_brain
                live_cfg = load_config()
                generated = ask_brain(history, live_cfg)
                if not generated or not generated.strip():
                    log.error(f"Chat {idx+1} ({name}): bot_brain returned empty reply; skip for human")
                    continue

                response = sanitize_for_avito(generated)
                if not response or not response.strip():
                    log.error(f"Chat {idx+1} ({name}): reply became empty after sanitize; skip for human")
                    continue

                log.info(f"Chat {idx+1}: Generated response: {response[:100]}")

                # Отправка: [data-marker='reply/input'] + Enter
                input_field = page.locator("[data-marker='reply/input']").first
                input_field.fill(response)
                time.sleep(1)
                input_field.press("Enter")
                time.sleep(2)

                processed[key] = preview
                processed_changed = True
                save_processed(processed)
                if booking_request:
                    _record_avito_alert(key, name, last_content)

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

            if "войти" in page.content().lower() or "вход" in page.url.lower():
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
