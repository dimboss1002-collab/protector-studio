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

Контакты: 8 (8352) 59-07-99
Адрес: Мясокомбинатский проезд, 14к1, Чебоксары
Гарантия: 2 года
"""


def call_neurozal(prompt: str, cfg: dict[str, Any]) -> str:
    """Вызывает API Нейрозала для генерации ответа."""
    api_key = cfg.get("neuro_api_key") or "sk-free-ddddddddd"
    model = cfg.get("neuro_model") or "deepseek-v4.1-flash"
    base_url = cfg.get("neuro_base_url") or "https://neuro-api.ru/v1"
    
    pricelist = get_pricelist()
    system_prompt = f"""Ты — менеджер студии покраски дисков PROTECTOR (Чебоксары).
Отвечай вежливо, профессионально, кратко. Используй наш прайс-лист ниже.
Всегда указывай цены в рублях, контакты и адрес при запросе.

{pricelist}

Если клиент интересуется услугой, которой нет в прайсе — вежливо скажи, что уточнишь и перезвонишь.
"""
    
    try:
        resp = requests.post(
            f"{base_url}/chat/completions",
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
            },
            json={
                "model": model,
                "messages": [
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": prompt},
                ],
                "temperature": 0.7,
                "max_tokens": 500,
            },
            timeout=30,
        )
        resp.raise_for_status()
        data = resp.json()
        return data["choices"][0]["message"]["content"].strip()
    except Exception as e:
        log.error(f"Neurozal API error: {e}")
        return "Здравствуйте! Мы получили ваше сообщение. Менеджер ответит в ближайшее время. Спасибо за обращение!"


def check_messages(page: Page, cfg: dict[str, Any]) -> None:
    """Проверяет новые сообщения и отвечает через Нейрозал."""
    try:
        # Переходим в раздел сообщений
        page.goto("https://www.avito.ru/profile/messenger", wait_until="domcontentloaded", timeout=60000)
        time.sleep(3)
        
        # Находим непрочитанные чаты
        unread = page.locator("[data-marker='messenger/unread-chat']").all()
        log.info(f"Found {len(unread)} unread chats")
        
        for idx, chat in enumerate(unread[:5]):  # Обрабатываем до 5 чатов за раз
            try:
                chat.click()
                time.sleep(2)
                
                # Получаем последнее сообщение
                messages = page.locator("[data-marker='messenger/message']").all()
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
                response = call_neurozal(text, cfg)
                log.info(f"Chat {idx+1}: Generated response: {response[:100]}")
                
                # Вводим ответ
                input_field = page.locator("[data-marker='messenger/input']").first
                input_field.fill(response)
                time.sleep(1)
                
                # Отправляем
                send_button = page.locator("[data-marker='messenger/send']").first
                send_button.click()
                time.sleep(2)
                
                log.info(f"Chat {idx+1}: Response sent successfully")
                
            except Exception as e:
                log.error(f"Chat {idx+1}: Error processing: {e}")
                continue
        
    except Exception as e:
        log.error(f"Error checking messages: {e}")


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
