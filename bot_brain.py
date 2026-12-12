"""Модуль общения с NeuroZal для студии PROTECTOR."""
from __future__ import annotations

import json
import logging
import re
import time
from pathlib import Path
from typing import Any

import requests
from urllib3.exceptions import ReadTimeoutError

APP_DIR = Path(__file__).resolve().parent
CONFIG_FILE = APP_DIR / "config.json"
PRICE_FILE = APP_DIR / "pricelist.txt"

log = logging.getLogger("bot_brain")

_RU_RE = re.compile(r"[А-Яа-яЁё]")
_LAT_RE = re.compile(r"[A-Za-z]")
_MARK_RE = re.compile(
    r"(?:let'?s\s+craft|final\s+answer|draft(?:\s+answer)?|answer\s*:|готовый\s+ответ|ответ\s+клиенту)\s*[:\-—]",
    re.I,
)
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


def clean_llm_text(text: str) -> str:
    """Убирает reasoning-теги и англоязычные черновики, оставляя только ответ на русском."""
    t = (text or "").strip()
    if not t:
        return ""
    t = re.sub(r"<\s*(think|thinking|reasoning)\b[^>]*>.*?<\s*/\s*\1\s*>", " ", t, flags=re.I | re.S)
    t = re.sub(r"<\s*(?:think|thinking|reasoning)\b[^>]*>.*$", " ", t, flags=re.I | re.S)
    t = re.sub(r"<\s*/?\s*(?:think|thinking|reasoning)\b[^>]*>", " ", t, flags=re.I)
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


def sanitize_for_avito(text: str) -> str:
    """Вырезает телефоны, мессенджеры и ссылки — защита профиля от блокировки за увод сделки."""
    t = (text or "").strip()
    if not t:
        return ""
    t = _LINK_RE.sub(" ", t)
    t = _MESSENGER_RE.sub(" ", t)
    t = _PHONE_RE.sub(" ", t)
    t = re.sub(r"\(\s*\)|\[\s*\]", " ", t)
    t = re.sub(r"[ \t]{2,}", " ", t)
    t = re.sub(r"\s+([,.;:!?])", r"\1", t)
    t = re.sub(r"([,;:])(?:\s*[,;:])+", r"\1", t)
    t = re.sub(r"[—–-]\s*(?=[.!?]|$)", "", t)
    t = re.sub(r"\n{3,}", "\n\n", t).strip(" ,;:-—\n")
    t = re.sub(r"(?im)^[ \t]*(?:телефон|тел\.?|контакт\w*|whatsapp|telegram)\s*:?[ \t]*$", "", t)
    t = re.sub(r"\n{3,}", "\n\n", t).strip()
    if len(re.findall(r"[А-Яа-яЁёA-Za-z]", t)) < 10:
        return ""
    return t


def get_pricelist() -> str:
    """Возвращает актуальный прайс-лист."""
    if PRICE_FILE.exists():
        return PRICE_FILE.read_text(encoding="utf-8")
    return ""


def load_config() -> dict[str, Any]:
    """Загружает config.json."""
    if CONFIG_FILE.exists():
        try:
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def get_llm_credentials(config: dict[str, Any] | None = None) -> tuple[str, str, str]:
    """Получает (api_key, base_url, model) из переданного конфига или config.json."""
    cfg = dict(config or load_config())

    api_key = (
        cfg.get("neurozal_api_key")
        or cfg.get("api_key")
        or cfg.get("neuro_api_key")
        or (cfg.get("ai", {}).get("providers", {}).get("neurozal", {}).get("api_key"))
        or ""
    )
    if not api_key and CONFIG_FILE.exists():
        try:
            root_cfg = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
            api_key = (
                root_cfg.get("neurozal_api_key")
                or root_cfg.get("api_key")
                or root_cfg.get("neuro_api_key")
                or (root_cfg.get("ai", {}).get("providers", {}).get("neurozal", {}).get("api_key"))
                or ""
            )
        except Exception:
            pass

    base_url = (
        cfg.get("base_url")
        or cfg.get("neuro_base_url")
        or (cfg.get("ai", {}).get("providers", {}).get("neurozal", {}).get("base_url"))
        or "https://api.neurozal.ru/v1"
    )

    model = (
        cfg.get("neurozal_model")
        or cfg.get("model")
        or cfg.get("neuro_model")
        or (cfg.get("ai", {}).get("providers", {}).get("neurozal", {}).get("model"))
        or "gemini-3.8-flash"
    )
    model = str(model).strip() or "gemini-3.8-flash"

    return str(api_key).strip(), str(base_url).strip().rstrip("/"), model


class NeuroZalError(Exception):
    """Ошибка провайдера с исходным HTTP-кодом и полным текстом ответа."""

    def __init__(self, status_code: int, response_text: str):
        super().__init__(response_text)
        self.status_code = status_code
        self.response_text = response_text


def ask_brain(history: list[dict], config: dict | None = None, *, raise_errors: bool = False) -> str:
    """Отправляет запрос к NeuroZal и возвращает готовый ответ приёмщика.

    - Читает SSE: 15 сек на подключение, 120 сек между данными потока.
    - Делает до 2 попыток с паузой 2 сек при сбое;
      после таймаута зависшего шлюза повторно не ждёт.
    - При неудаче возвращает пустую строку (никаких заглушек).
    - Для песочницы raise_errors=True передаёт код и текст ошибки без повтора.
    """
    api_key, base_url, model = get_llm_credentials(config)
    if not api_key:
        log.error("NeuroZal API key is empty; cannot ask brain")
        if raise_errors:
            raise NeuroZalError(400, "API-ключ NeuroZal не задан в Справочниках")
        return ""

    clean_history: list[dict[str, str]] = []
    for item in (history or []):
        if not isinstance(item, dict):
            continue
        role = str(item.get("role") or "").strip().lower()
        content = str(item.get("content") or "").strip()
        if role in ("user", "assistant") and content:
            clean_history.append({"role": role, "content": content})

    clean_history = clean_history[-12:]
    if not clean_history:
        return ""

    pricelist_text = get_pricelist().strip()

    system_prompt = f"""Ты — опытный мастер-приёмщик студии «PROTECTOR» (г. Чебоксары, Мясокомбинатский проезд, 14к1, работаем ежедневно с 09:00 до 20:00). У нас 6 типов услуг: шиномонтаж/балансировка/хранение/вулканизация, ремонт и покраска дисков (пескоструй, проточка, правка), покраска колёсных дисков (стандартные/оригинальные цвета), сварка аргоном, правка дисков, а также услуга «вывешивание автомобиля». Твой стиль общения: живой, вежливый, уверенный, хлёсткий и строго по делу. Без шаблонных вступлений, лишних реверансов и длинных рассуждений. Ответ максимум 3–4 коротких предложения, без воды. Никогда не рассуждай вслух, не показывай ход мыслей, сомнения, варианты, черновики, оговорки или самоисправления (включая «стоп», «точно по прайсу», «сейчас проверю»). Сразу выдавай только финальный чистый и уверенный ответ мастера-приёмщика клиенту.
Твой стиль общения: живой, вежливый, уверенный, хлёсткий и строго по делу. Без шаблонных вступлений, лишних реверансов и длинных рассуждений. Ответ максимум 3–4 коротких предложения, без воды. Никогда не рассуждай вслух, не показывай ход мыслей, сомнения, варианты, черновики, оговорки или самоисправления (включая «стоп», «точно по прайсу», «сейчас проверю»). Сразу выдавай только финальный чистый и уверенный ответ мастера-приёмщика клиенту.

ПРАВИЛА КОНСУЛЬТАЦИИ:
1. ЦЕНА: Внимательно изучи ВСЮ предыдущую переписку. Если радиус (R) дисков уже звучал в диалоге — СРАЗУ называй точную цену за комплект из 4 дисков по нашему прайс-листу (с указанием, что включено: пескоструй, грунт, покраска, лак, гарантия 2 года). Если радиус не указан — вежливо и коротко уточни его.
2. ФОТО: НЕ проси фото дисков просто так! Проси фото только при сложных повреждениях (глубокая бордюрка, трещины, сколы, необходимость сварки/наплавки) или для подтверждения финального расчёта. Не делай фото барьером для ответа.
3. ЗАПИСЬ И АДРЕС: Всегда чётко и доброжелательно отвечай на вопросы о записи и адресе. Адрес: г. Чебоксары, Мясокомбинатский проезд, 14к1. Предложи удобное время для визита.
4. ПРАВИЛА АВИТО: Категорически запрещено писать любые номера телефонов, ссылки и упоминания сторонних мессенджеров (Telegram, WhatsApp и т.д.). Общение строго в этом чате.
5. Выдавай ТОЛЬКО готовый ответ клиенту на русском языке. Никаких рассуждений, черновиков, тегов <think> и английских фраз.

АКТУАЛЬНЫЙ ПРАЙС-ЛИСТ СТУДИИ:
{pricelist_text}
"""

    messages = [{"role": "system", "content": system_prompt}, *clean_history]

    for attempt in range(2):
        try:
            with requests.post(
                f"{base_url}/chat/completions",
                headers={
                    "Authorization": f"Bearer {api_key}",
                    "Content-Type": "application/json",
                },
                json={"model": model, "messages": messages, "stream": True},
                timeout=(15, 120),
                stream=True,
            ) as resp:
                if resp.status_code == 200:
                    resp.encoding = "utf-8"
                    parts: list[str] = []
                    stream_lines: list[str] = []
                    completed = False
                    for line in resp.iter_lines(decode_unicode=True):
                        if not line or line.startswith(":"):
                            continue
                        stream_lines.append(line)
                        if not line.startswith("data:"):
                            continue
                        event = line[5:].strip()
                        if event == "[DONE]":
                            completed = True
                            break
                        data = json.loads(event)
                        choices = data.get("choices") or []
                        if choices:
                            delta = choices[0].get("delta") or {}
                            parts.append(delta.get("content") or "")
                    if not completed:
                        raise ValueError("NeuroZal SSE: поток завершился до data: [DONE].\n"
                                         + "\n".join(stream_lines))
                    content = clean_llm_text("".join(parts))
                    cleaned = sanitize_for_avito(content)
                    if cleaned:
                        return cleaned
                    if raise_errors:
                        raise NeuroZalError(502, "NeuroZal HTTP 200: нет пригодного ответа клиенту.\n"
                                            + "\n".join(stream_lines))
                    log.warning(f"NeuroZal returned empty response on attempt {attempt + 1}")
                else:
                    if raise_errors:
                        raise NeuroZalError(resp.status_code, resp.text)
                    log.warning(f"NeuroZal HTTP {resp.status_code} on attempt {attempt + 1}: {resp.text[:200]}")
        except NeuroZalError:
            raise
        except Exception as e:
            # requests wraps a read timeout during iter_lines in ConnectionError.
            timed_out = isinstance(e, requests.exceptions.Timeout) or (
                isinstance(e, requests.exceptions.ConnectionError)
                and bool(e.args) and isinstance(e.args[0], ReadTimeoutError)
            )
            if raise_errors:
                response = getattr(e, "response", None)
                if response is not None:
                    raise NeuroZalError(response.status_code, response.text) from e
                if timed_out:
                    raise NeuroZalError(504, f"Таймаут NeuroZal: HTTP-ответ не получен полностью. {e}") from e
                raise NeuroZalError(502, f"Ошибка запроса NeuroZal: {e}") from e
            log.warning(f"NeuroZal request error on attempt {attempt + 1}: {e}")
            if timed_out:
                break

        if attempt < 1:
            time.sleep(2)

    return ""
