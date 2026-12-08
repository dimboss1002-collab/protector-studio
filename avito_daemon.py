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
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import requests
from playwright.sync_api import sync_playwright, Page, BrowserContext

APP_DIR = Path(__file__).resolve().parent
CONFIG_FILE = APP_DIR / "kassa_desktop" / "config.json"
PROFILE_DIR = APP_DIR / "avito_profile"
PRICE_FILE = APP_DIR / "pricelist.txt"
PROCESSED_FILE = APP_DIR / "processed_avito_chats.json"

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
    model = merged.get("model", (0.0, ""))[1]
    if not model or model.lower() in ("deepseek-v4.1-flash", "deepseek-v4.1-flash-1017"):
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


SAFE_REPLY = (
    "Здравствуйте! Пришлите, пожалуйста, фото дисков прямо в этот чат Авито — так мы точно "
    "рассчитаем стоимость. Приезжайте на осмотр: г. Чебоксары, Мясокомбинатский проезд, 14к1, "
    "ежедневно с 09:00 до 20:00. Или нажмите кнопку «Позвонить» в объявлении Авито."
)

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
        return SAFE_REPLY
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
        return SAFE_REPLY
    return t


def _post_neurozal(url: str, headers: dict, payload: dict):
    """Чистый POST в Нейрозал: только стандартные поля (model, messages, temperature, max_tokens)."""
    return requests.post(url, headers=headers, json=payload, timeout=90)


def call_neurozal(prompt: str, cfg: dict[str, Any]) -> str:
    """Вызывает API Нейрозала для генерации ответа."""
    settings = _llm_settings(cfg)
    api_key = settings["api_key"]
    model = settings["model"]
    base_url = settings["base_url"]
    if not api_key:
        log.error("Neurozal API key not found in kassa_desktop/config.json or tg_bot/telegram_calc_config.json")
        return "Здравствуйте! Мы получили ваше сообщение. Менеджер ответит в ближайшее время. Спасибо за обращение!"
    
    pricelist = sanitize_for_avito(get_pricelist())
    system_prompt = f"""Выдавай ТОЛЬКО готовый короткий ответ клиенту на русском языке (2–4 предложения). Категорически запрещено писать рассуждения, черновики и английский текст.
Ты — менеджер студии покраски дисков PROTECTOR (Чебоксары).
Отвечай вежливо, профессионально, кратко. Используй наш прайс-лист ниже.
Всегда указывай цены в рублях и адрес при запросе.
ВАЖНО: если клиент НЕ указал диаметр (радиус R) дисков или объём работ, категорически запрещено называть цену наугад. Вежливо поприветствуй клиента, уточни диаметр (R), нужен ли комплект (4 шт.) или один диск, какие работы требуются (покраска, проточка, правка, сварка) и попроси прислать фото дисков в чат для точного расчёта.

{pricelist}

ПРАВИЛА АВИТО (нарушать нельзя — за это блокируют профиль):
- НИКОГДА не пиши номер телефона и любые цифровые комбинации, похожие на телефонный номер.
- НИКОГДА не упоминай WhatsApp, Telegram, Viber, мессенджеры, соцсети, e-mail и внешние ссылки.
- Не предлагай «связаться напрямую», «написать в мессенджер» или перейти на другой сайт.
- Общение только в этом чате Авито.

Вместо контактов всегда предлагай один из вариантов:
- прислать фото дисков прямо в этот чат Авито — так мы точно рассчитаем стоимость;
- приехать на осмотр: г. Чебоксары, Мясокомбинатский проезд, 14к1, ежедневно с 09:00 до 20:00;
- нажать кнопку «Позвонить» прямо в объявлении Авито.

Если клиент интересуется услугой, которой нет в прайсе — вежливо скажи, что уточнишь и ответишь здесь же в чате.
"""
    
    try:
        resp = _post_neurozal(
            f"{base_url}/chat/completions",
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
            },
            payload={
                "model": model,
                "messages": [
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": prompt},
                ],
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
        return answer or "Здравствуйте! Мы получили ваше сообщение. Менеджер ответит в ближайшее время."
    except Exception as e:
        log.error(f"Neurozal API error: {e}")
        return "Здравствуйте! Мы получили ваше сообщение. Менеджер ответит в ближайшее время. Спасибо за обращение!"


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


_CHAT_ROW_SELECTORS = [
    "[data-marker='messenger/chat']",
    "[data-marker^='messenger/chat']",
    "a[href*='messenger'][href*='chat']",
]
_PREVIEW_TIME_RE = re.compile(r"^(?:\d{1,2}:\d{2}|сегодня|вчера|пн|вт|ср|чт|пт|сб|вс|\d{1,2}\.\d{1,2}(?:\.\d{2,4})?)$", re.I)


def find_chat_rows(page: Page, limit: int = 7) -> list:
    """Возвращает верхние строки списка чатов (до limit штук)."""
    for sel in _CHAT_ROW_SELECTORS:
        try:
            rows = page.locator(sel).all()
        except Exception:
            rows = []
        if rows:
            return rows[:limit]
    return []


def chat_row_info(row) -> tuple[str, str, str]:
    """Возвращает (key, name, preview) для строки чата."""
    try:
        text = row.inner_text().strip()
    except Exception:
        return "", "", ""
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    name = lines[0] if lines else ""
    body = [l for l in lines[1:] if not _PREVIEW_TIME_RE.match(l)]
    preview = body[-1] if body else ""
    key = ""
    for attr in ("data-chat-id", "data-id", "data-marker", "href"):
        try:
            value = row.get_attribute(attr)
        except Exception:
            value = None
        if value:
            key = f"{attr}:{value}"
            break
    if not key:
        try:
            link = row.locator("a[href]").first
            if link.count():
                key = f"href:{link.get_attribute('href')}"
        except Exception:
            pass
    if not key:
        key = f"name:{name}"
    return key, name, preview


def _preview_is_ours(preview: str) -> bool:
    return preview.lstrip().lower().startswith(("вы:", "вы :"))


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
        rows = find_chat_rows(page, limit=7)
        log.info(f"Found {len(rows)} chat rows")

        for idx, row in enumerate(rows[:5]):  # Обрабатываем до 5 чатов за раз
            try:
                key, name, preview = chat_row_info(row)
                if not key:
                    log.info(f"Chat {idx+1}: no key (name={name!r}), skip")
                    continue
                if not preview:
                    log.info(f"Chat {idx+1} ({name}): empty preview, skip")
                    continue
                if _preview_is_ours(preview):
                    log.info(f"Chat {idx+1} ({name}): last message is ours, skip")
                    continue
                if processed.get(key) == preview:
                    log.info(f"Chat {idx+1} ({name}): already processed, skip")
                    continue

                row.click()
                time.sleep(2)

                # Получаем последнее сообщение
                messages = page.locator("[data-marker='message']").all()
                if not messages:
                    log.warning(f"Chat {idx+1}: no messages found")
                    continue

                last_message = messages[-1]
                text = last_message.inner_text().strip()

                if not text:
                    log.warning(f"Chat {idx+1}: empty message")
                    continue

                log.info(f"Chat {idx+1}: Incoming message: {text[:100]}")

                # Генерируем ответ через Нейрозал
                response = sanitize_for_avito(call_neurozal(text, cfg))
                log.info(f"Chat {idx+1}: Generated response: {response[:100]}")

                # Вводим ответ
                input_field = page.locator("[data-marker='reply/input']").first
                input_field.fill(response)
                time.sleep(1)

                # Отправляем
                send_button = page.locator("[data-marker='reply/send'], [data-marker='messenger/send']").first
                send_button.click()
                time.sleep(2)

                processed[key] = preview
                processed_changed = True
                save_processed(processed)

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
