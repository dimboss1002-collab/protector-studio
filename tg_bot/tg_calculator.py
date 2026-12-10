"""Телеграм-бот-калькулятор «PROTECTOR» (Чебоксары) — гибридный режим.

Режим 1 (кнопки): мгновенный расчёт без токенов.
Режим 2 (живой текст): через Нейрозал gemini-3.8-flash с историей и прайсом.

Команда /update скачивает свежий архив с GitHub и обновляет код.
Релиз: https://github.com/dimboss1002-collab/protector-avito-updates/raw/main/protector-avito.zip

Запуск:
  TELEGRAM_CALC_TOKEN=<токен> python tg_calculator.py
(или укажите token в telegram_calc_config.json)
"""
from __future__ import annotations

import json
import html
import os
import re
import shutil
import sys
import tempfile
import time
import zipfile
from datetime import datetime
from pathlib import Path
from collections import deque

import requests

PROJECT_DIR = Path(__file__).resolve().parent
STUDIO_ROOT = PROJECT_DIR.parent  # корень репозитория
GITHUB_UPDATE = "https://github.com/dimboss1002-collab/protector-avito-updates/raw/main/protector-avito.zip"
TELEGRAM_API = "https://api.telegram.org"

SERVICES = [
    {"k": "shinomontazh", "service": "Шиномонтаж / балансировка", "units": 0},
    {"k": "pokraska", "service": "Покраска дисков", "units": 0},
    {"k": "pravka", "service": "Правка диска", "units": 0},
    {"k": "protochka", "service": "Алмазная проточка", "units": 0},
    {"k": "remont", "service": "Ремонт шин", "units": 0},
    {"k": "dimet", "service": "Димет / сварка", "units": 0},
    {"k": "hanging", "service": "Вывешивание автомобиля (2 000 ₽ + шиномонтаж)", "units": 0},
]
TURNING_PRICE = {13:(4000,4500),14:(4000,4500),15:(4500,5500),16:(5500,6500),17:(6000,7500),18:(6500,8500),19:(7500,9500),20:(8500,10500),21:(9500,11500),22:(10500,12500),23:(12000,13500)}
STRAIGHTEN_PRICE = {13:700,14:800,15:900,16:1000,17:1200,18:1500,19:1700,20:2000,21:2500,22:2500,23:2500}
SIZES = list(range(13, 24))  # R13 .. R23
PAINT_COLORS_STANDARD = ["черный глянец", "черный сатин", "графит (мерседес)"]
PAINT_COLORS_ORIGINAL = ["алюмохром", "австр. серебро", "кэнди", "со своим цветом"]
PAINT_COLORS = PAINT_COLORS_STANDARD + PAINT_COLORS_ORIGINAL  # обратная совместимость


def paint_colors_for(paint_type) -> list[str]:
    """Цвета по типу покраски: 0/None — стандартная, 1 — оригинальная."""
    return PAINT_COLORS_ORIGINAL if paint_type == 1 else PAINT_COLORS_STANDARD
PAINT_TYPES = ["стандартная", "оригинальная"]  # 0 или 1

# Шиномонтаж: типы авто и доступные радиусы
SHINO_TYPES = [
    ("Легковые", "light", list(range(13, 23))),   # R13-R22
    ("Кроссоверы / Внедорожники / Минивэны", "suv", list(range(14, 22))),  # R14-R21
    ("Джипы", "jeep", list(range(15, 23))),        # R15-R22+
    ("Газель / Транзит", "gazel", []),             # без радиуса
]

# Прайс шиномонтажа (цена за 1 колесо, полный комплекс: снятие+монтаж+балансировка)
SHINO_PRICE = {
    ("light", 13): 400, ("light", 14): 400, ("light", 15): 475, ("light", 16): 500,
    ("light", 17): 600, ("light", 18): 700, ("light", 19): 825, ("light", 20): 950,
    ("light", 21): 950, ("light", 22): 950,
    ("suv", 14): 650, ("suv", 15): 650, ("suv", 16): 650, ("suv", 17): 800,
    ("suv", 18): 800, ("suv", 19): 950, ("suv", 20): 950, ("suv", 21): 1100,
    ("jeep", 15): 1000, ("jeep", 16): 1000, ("jeep", 17): 1000, ("jeep", 18): 1000,
    ("jeep", 19): 1000, ("jeep", 20): 1000, ("jeep", 21): 1100, ("jeep", 22): 1100,
    ("gazel", None): 650,  # 4 100 ₽ за 6 колёс или 650₽/колесо
}

# Прайс покраски дисков (цена за комплект 4 диска: стандартная, оригинальная)
PAINT_PRICE = {
    13: (9000, 10000), 14: (9000, 10000), 15: (11500, 13000), 16: (12500, 14500),
    17: (14500, 16500), 18: (16000, 18500), 19: (17000, 20500), 20: (19000, 22000),
    21: (20500, 24500), 22: (21500, 26500), 23: (22500, 28000),
}  # (стандартная, оригинальная)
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


def _plain(text: str) -> str:
    """Убираем HTML-теги — аварийный вариант, если Telegram не разобрал разметку."""
    return re.sub(r"<[^>]{1,40}>", "", text)


def md_to_html(text: str) -> str:
    """Модель отвечает в Markdown: **жирный** и `код` → разметка Telegram."""
    text = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", text)
    text = re.sub(r"(?<![\w*])\*([^*\n]+)\*(?![\w*])", r"<i>\1</i>", text)
    text = re.sub(r"`([^`\n]+)`", r"<code>\1</code>", text)
    return text.replace("&", "&amp;").replace("&amp;lt;", "&lt;").replace("&amp;gt;", "&gt;")


def send(chat_id, token, text, buttons=None):
    # Split the complete price on line boundaries without breaking HTML entities.
    if len(text)>3900:
        chunks=[];current=''
        for line in text.splitlines(keepends=True):
            if len(current)+len(line)>3900:
                chunks.append(current);current=''
            current+=line
        if current:chunks.append(current)
        if len(chunks)>1:
            for index,chunk in enumerate(chunks):
                result=send(chat_id,token,chunk,buttons if index==len(chunks)-1 else None)
            return result
    payload = {"chat_id": chat_id, "text": text, "parse_mode": "HTML"}
    if buttons:
        payload["reply_markup"] = {"inline_keyboard": buttons}
    res = api("sendMessage", token, **payload)
    if not res.get("ok"):
        # Telegram отверг HTML (например, символ "<" в тексте) — шлём простым текстом,
        # иначе сообщение молча пропадает и бот «молчит».
        print(f"[!] sendMessage HTML failed: {res.get('description')} — повтор без разметки")
        payload.pop("parse_mode", None)
        payload["text"] = _plain(text)
        res = api("sendMessage", token, **payload)
        if not res.get("ok"):
            print(f"[!] sendMessage failed: {res.get('description')}")
    return res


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
CHAT_HISTORY: dict[int, deque] = {}  # последние 8 сообщений для контекста LLM


def load_pricelist() -> str:
    """Корневой прайс; резервная копия рядом с ботом для отдельного развёртывания."""
    for pricelist_path in (STUDIO_ROOT / 'pricelist.txt', PROJECT_DIR / 'pricelist.txt'):
        try:
            return pricelist_path.read_text(encoding='utf-8')
        except OSError:
            pass
    lines = ['Прайс PROTECTOR (Чебоксары)', 'Покраска, комплект 4 диска: стандарт / оригинал']
    lines += [f'R{r}: {fmt(a)} / {fmt(b)}' for r, (a,b) in PAINT_PRICE.items()]
    lines += ['MOTO: 8 000 / 10 000 ₽', 'Алмазная проточка, комплект 4 диска: одноширокие / разноширокие']
    lines += [f'R{r}: {fmt(a)} / {fmt(b)}' for r, (a,b) in TURNING_PRICE.items()]
    lines += ['Правка литых дисков, за 1 диск:']
    lines += [f'R{r}: от {fmt(price)}' for r,price in STRAIGHTEN_PRICE.items()]
    lines += ['Раскатка штампованных R14/R15/R16: 500 ₽', 'Шиномонтаж, за 1 колесо:']
    lines += [f'{kind} R{radius or "любой"}: {fmt(price)}' for (kind,radius),price in SHINO_PRICE.items()]
    lines += ['light — легковые; suv — кроссоверы; jeep — джипы; gazel — Газель/Транзит',
              'Газель/Транзит: 4 100 ₽ за 6 колёс. Профиль <45: +150 ₽/колесо.',
              'Ремонт шин: жгут 300 ₽; заплатка/грибок от 450 ₽; кордовая от 600 ₽; боковой порез от 800–3 000 ₽; камера 300 ₽.',
              'Сварка (аргон): от 700 ₽. Димет — оценка после осмотра, отдельной цены в прайсе нет.',
              'Вывешивание автомобиля на спецподставки — 2 000 ₽ + шиномонтаж по прайсу.',
              f'Телефон: {PHONE}. Адрес: {ADDRESS}']
    return '\n'.join(lines)


DEFAULT_BASE_URL = "https://api.neurozal.ru/v1"
DEFAULT_MODEL = "gemini-3.8-flash"
# Актуальные имена моделей Нейрозала (алиасы приводятся к каноничному виду)
MODEL_ALIASES = {
    "gemini-3.8-flash": DEFAULT_MODEL,
    "deepseek-v4.1-flash": "deepseek-v4.1-flash",
    "deepseek-v4.1-flash-1017": "deepseek-v4.1-flash",
    "deepseek-v4.1-chat": "DeepSeek-V4.1-Chat",
}
# Источники: Telegram-конфиг и корневой config.json (его правит Касса).
# Файлы перечитываются на каждый запрос,
# поэтому новый ключ из Кассы подхватывается без перезапуска ботов.
LLM_CONFIG_FILES = (
    PROJECT_DIR / "telegram_calc_config.json",
    STUDIO_ROOT / "config.json",
)


def _norm_model(model: str) -> str:
    model = (model or "").strip()
    return MODEL_ALIASES.get(model.lower(), model or DEFAULT_MODEL)


def _llm_from_file(path: Path) -> dict:
    """Достаёт base_url/api_key/model из одного JSON-файла (плоско или через ai.providers)."""
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    out: dict[str, str] = {}
    for key, names in (
        ("api_key", ("llm_api_key", "neuro_api_key", "neurozal_api_key", "api_key")),
        ("base_url", ("llm_base_url", "neuro_base_url", "neurozal_base_url", "base_url")),
        ("model", ("llm_model", "neuro_model", "neurozal_model", "model")),
    ):
        for name in names:
            value = data.get(name)
            if isinstance(value, str) and value.strip():
                out[key] = value.strip()
                break
    ai = data.get("ai") if isinstance(data.get("ai"), dict) else {}
    providers = ai.get("providers") if isinstance(ai.get("providers"), dict) else {}
    provider = providers.get("neurozal") or providers.get(ai.get("active_provider") or "") or {}
    if isinstance(provider, dict):
        for key, name in (("api_key", "api_key"), ("base_url", "base_url"), ("model", "model")):
            value = provider.get(name)
            if key not in out and isinstance(value, str) and value.strip():
                out[key] = value.strip()
    return out


def load_llm_config() -> dict:
    """Настройки Нейрозала: telegram_calc_config.json / корневой config.json.

    Побеждает файл, изменённый последним, — поэтому ключ, сохранённый в интерфейсе
    Кассы, сразу применяется и в Telegram-боте, и в Авито-боте (файлы читаются
    на каждый запрос, кеша нет).
    """
    env_key = (os.getenv("NEUROZAL_API_KEY") or os.getenv("LLM_API_KEY") or "").strip()
    best: dict[str, tuple[float, str]] = {}
    for path in LLM_CONFIG_FILES:
        part = _llm_from_file(path)
        try:
            mtime = path.stat().st_mtime
        except OSError:
            mtime = 0.0
        for key, value in part.items():
            if key not in best or mtime > best[key][0]:
                best[key] = (mtime, value)
    api_key = env_key or (best["api_key"][1] if "api_key" in best else "")
    return {
        "base_url": best.get("base_url", (0, DEFAULT_BASE_URL))[1] or DEFAULT_BASE_URL,
        "api_key": api_key,
        "model": _norm_model(best.get("model", (0, ""))[1]),
        "enabled": bool(api_key),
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
    # теги размышлений (в т.ч. незакрытые)
    t = re.sub(r"<\s*(think|thinking|reasoning)\b[^>]*>.*?<\s*/\s*\1\s*>", " ", t, flags=re.I | re.S)
    t = re.sub(r"<\s*(?:think|thinking|reasoning)\b[^>]*>.*$", " ", t, flags=re.I | re.S)
    t = re.sub(r"<\s*/?\s*(?:think|thinking|reasoning)\b[^>]*>", " ", t, flags=re.I)
    # всё до последнего маркера черновика («Let's craft:» и т.п.)
    marks = list(_MARK_RE.finditer(t))
    if marks:
        t = t[marks[-1].end():]
    t = t.lstrip(" \n:—-\"«'")
    # англоязычный черновик перед русским ответом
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


def _post_llm(url: str, headers: dict, payload: dict):
    """Чистый POST в Нейрозал: только стандартные поля (model, messages, temperature, max_tokens)."""
    return requests.post(url, headers=headers, json=payload, timeout=50)


def ask_llm(user_message: str, chat_id: int) -> str:
    """Запрос в LLM Нейрозала с историей и прайсом."""
    cfg = load_llm_config()
    if not cfg["api_key"] or not cfg["enabled"]:
        print("[!] LLM: ключ Нейрозала не найден в telegram_calc_config.json / config.json")
        return ("Не могу подключиться к нейросети: не задан ключ Нейрозала. "
                "Введите его в Кассе → Настройки → Подключения. "
                "Пока подскажу по кнопкам меню ниже или по телефону: " + PHONE)
    
    # Загружаем историю
    if chat_id not in CHAT_HISTORY:
        CHAT_HISTORY[chat_id] = deque(maxlen=8)
    history = CHAT_HISTORY[chat_id]
    
    # Системный промпт с прайсом
    pricelist = load_pricelist()
    system_prompt = f"""Выдавай ТОЛЬКО готовый короткий ответ клиенту на русском языке (2–4 предложения). Категорически запрещено показывать внутренние рассуждения, сомнения, варианты, черновики и самоисправления в любом виде (например, «стоп, точно по прайсу»). Сразу выдавай только финальный чистый и уверенный ответ мастера-приёмщика, без воды.
Ты — старший менеджер студии реставрации дисков и бережного шиномонтажа «PROTECTOR» (Чебоксары, Мясокомбинатский проезд, 14к1, тел. 8 (8352) 59-07-99).
Отвечай вежливо, коротко и точно по прайсу. При необходимости уточняй детали или предлагай прислать фото дисков.
ВАЖНО: если клиент НЕ указал диаметр (радиус R) дисков или объём работ, категорически запрещено называть цену наугад. Вежливо поприветствуй клиента, уточни диаметр (R), нужен ли комплект (4 шт.) или один диск, какие работы требуются (покраска, проточка, правка, сварка) и попроси прислать фото дисков для точного расчёта.
АЛМАЗНАЯ ПРОТОЧКА: цены за комплект из 4 дисков; R17 — 6 000 ₽ одноширокие или 7 500 ₽ разноширокие. Уточни тип комплекта, не придумывай формулы. Димет не имеет отдельной фиксированной цены в прайсе, сварка (аргон) от 700 ₽. Вывешивание автомобиля — 2 000 ₽ плюс шиномонтаж по прайсу.

АКТУАЛЬНЫЙ ПРАЙС:
{pricelist}

Примеры ответов:
- «Лада Веста R16 легковой комплексный шиномонтаж = 2 000₽ за 4 колеса (500₽/колесо)»
- «Покраска R17: стандарт 14 500 ₽, оригинал 16 500 ₽ за комплект (4 диска), пескоструй и подготовка включены»
- «Правка литого диска R17 от 1 200 ₽ за диск, точная цена после осмотра. Пришлите фото повреждений»
"""
    
    # Собираем сообщения
    messages = [{"role": "system", "content": system_prompt}]
    for role, content in history:
        messages.append({"role": role, "content": content})
    messages.append({"role": "user", "content": user_message})
    
    url = cfg['base_url'].rstrip('/') + '/chat/completions'
    headers = {'Authorization': f"Bearer {cfg['api_key']}", 'Content-Type': 'application/json'}
    payload = {'model': cfg['model'], 'messages': messages, 'temperature': 0.25, 'max_tokens': 400}
    for attempt in range(2):
        try:
            resp = _post_llm(url, headers, payload)
            resp.raise_for_status()
            data = resp.json()
            message = (data.get('choices') or [{}])[0].get('message') or {}
            if message.get('reasoning_content'):
                message = dict(message)
                message.pop('reasoning_content', None)
            answer = clean_llm_text(message.get('content') or '')
            if not answer:
                raise ValueError('пустой ответ модели')
            history.append(('user', user_message))
            history.append(('assistant', answer))
            return answer
        except Exception as exc:
            print(f'[!] LLM attempt {attempt+1}/2 failed: {type(exc).__name__}')
            if attempt == 0:
                time.sleep(2)
    return ''



def calc_price(service: dict, size: int | None, color: str | None = None, count: int | None = None) -> int:
    key = service['k']
    if key == 'pokraska' and size in PAINT_PRICE:
        return PAINT_PRICE[size][1 if color in PAINT_COLORS_ORIGINAL else 0]
    if key == 'protochka' and size in TURNING_PRICE:
        return TURNING_PRICE[size][0]
    if key == 'pravka' and size in STRAIGHTEN_PRICE:
        return STRAIGHTEN_PRICE[size] * (count or 1)
    if key == 'hanging':
        return 2000
    raise ValueError('Для этой услуги требуется уточнение, используйте прайс')


def quote_text(state: dict) -> str:
    sv = SERVICES[state["sv"]]
    if sv["k"] == "shinomontazh":
        car_type = state.get("car_type")
        size = state.get("size")
        if car_type == "gazel":
            price_one = SHINO_PRICE[("gazel", None)]
            price_set = 4100  # 6 колёс Газели, округлённо
            lines = ["🛞 <b>Ваш расчёт PROTECTOR</b>",
                     "Услуга: Шиномонтаж / балансировка",
                     "Тип авто: Газель / Транзит (все диаметры)",
                     "",
                     f"💰 Цена за комплект (6 колёс) = <b>{fmt(price_set)}</b>",
                     f"За 1 колесо = {fmt(price_one)}",
                     "",
                     f"📞 {PHONE}\n📍 {ADDRESS}"]
            return "\n".join(lines)
        else:
            price_one = SHINO_PRICE.get((car_type, size), 500)
            price_set = price_one * 4
            car_label = next((name for name, key, _ in SHINO_TYPES if key == car_type), "—")
            lines = ["🛞 <b>Ваш расчёт PROTECTOR</b>",
                     "Услуга: Шиномонтаж / балансировка",
                     f"Тип авто: {car_label}",
                     f"Диаметр: R{size}",
                     "",
                     f"💰 Цена за комплект (4 колеса) = <b>{fmt(price_set)}</b>",
                     f"За 1 колесо = {fmt(price_one)}",
                     "",
                     "ℹ️ Профиль &lt; 45 — доп. +150 ₽/колесо",
                     f"📞 {PHONE}\n📍 {ADDRESS}"]
            return "\n".join(lines)
    else:
        size = state.get("size")
        color = state.get("color")
        paint_type = state.get("paint_type")
        lines = ["🛞 <b>Ваш расчёт PROTECTOR</b>",
                 f"Услуга: {sv['service']}",
                 f"Диаметр: {f'R{size}' if size else '—'}"]
        if sv["k"] == "pokraska":
            if size and size in PAINT_PRICE:
                std_price, orig_price = PAINT_PRICE[size]
                price = orig_price if paint_type == 1 else std_price
                paint_label = PAINT_TYPES[paint_type] if paint_type in (0, 1) else "стандартная"
                lines.append(f"Тип: {paint_label}")
                lines.append(f"Цвет: {color or 'свой'}")
                lines.append("")
                lines.append(f"💰 <b>{fmt(price)} за комплект (4 диска)</b>")
            else:
                price = calc_price(sv, size, color)
                lines.append(f"Цвет: {color or 'свой'}")
                lines.append("")
                lines.append(f"💰 <b>{fmt(price)}</b>")
        elif sv['k'] == 'protochka':
            one, mixed = TURNING_PRICE[size]
            lines += ['', f'💰 Одноширокие: <b>{fmt(one)}</b>; разноширокие: <b>{fmt(mixed)}</b> за комплект 4 диска.']
        elif sv['k'] == 'pravka':
            lines += ['', f'💰 Литой диск: <b>от {fmt(STRAIGHTEN_PRICE[size])} за 1 диск</b>.']
            if size in (14,15,16):
                lines.append('Раскатка штампованного: 500 ₽ за 1 диск.')
        elif sv['k'] == 'remont':
            lines += ['', 'Жгут: 300 ₽; заплатка/грибок: от 450 ₽; кордовая заплатка: от 600 ₽; боковой порез: от 800–3 000 ₽; камера: 300 ₽.']
        elif sv['k'] == 'dimet':
            lines += ['', 'Сварка (аргон): от 700 ₽. Димет — цена после осмотра.']
        elif sv['k'] == 'hanging':
            lines += ['', 'Вывешивание автомобиля на спецподставки: <b>2 000 ₽ + шиномонтаж по прайсу</b>.']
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
    
    # Команды
    if text in ("/start", "Меню"):
        STATE.pop(chat_id, None)
        buttons = keyboard([(sv["service"], f"sv:{i}") for i, sv in enumerate(SERVICES)])
        buttons.append([{"text": "📋 Полный прайс", "callback_data": "price"}])
        send(chat_id, token,
             "🛞 <b>PROTECTOR</b> — студия реставрации дисков и шиномонтаж, Чебоксары\n"
             "Мясокомбинатский пр., 14к1 · 📞 " + PHONE + "\n\n"
             "Выберите услугу кнопками <b>или напишите вопрос</b> — отвечу сразу 👇",
             buttons)
        return
    if text == "/update":
        do_update(chat_id, token)
        return
    if text == "/help":
        send(chat_id, token, "Команды: /start — меню, /price — прайс.\n\nИли просто напишите вопрос — я отвечу!")
        return
    if text == "/price":
        send(chat_id, token, build_price_text())
        return
    
    # Гибридный режим: произвольный текст → Нейрозал
    # Любое не-команда и не-пустое сообщение идёт в LLM
    if text and not text.startswith("/"):
        # Показываем «печатает» пока ждём ответа
        api("sendChatAction", token, chat_id=chat_id, action="typing")
        answer = ask_llm(text, chat_id)
        if not answer:
            return
        # Добавляем кнопки меню под ответ
        buttons = [[{"text": "📋 Меню услуг", "callback_data": "restart"}]]
        send(chat_id, token, md_to_html(answer), buttons)
        return
    
    send(chat_id, token, "Нажмите /start, чтобы открыть меню 🙌")


def start_service(token: str, chat_id: int) -> None:
    st = STATE[chat_id]
    sv = SERVICES[st["sv"]]
    if sv["k"] == "shinomontazh":
        ask_car_type(token, chat_id)
    elif sv['k'] in ('hanging', 'remont', 'dimet'):
        st.pop('size', None)
        send(chat_id, token, quote_text(st))
    elif sv["units"]:
        buttons = keyboard([(f"{n} колеса", f"cnt:{n}") for n in (2, 4)] + [("1 колесо", "cnt:1")], width=2)
        send(chat_id, token, f"Сколько колёс? ({sv['service']})", buttons)
    else:
        ask_size(token, chat_id)


def ask_car_type(token: str, chat_id: int) -> None:
    buttons = keyboard([(name, f"car:{key}") for name, key, _ in SHINO_TYPES], width=1)
    send(chat_id, token, "Выберите тип автомобиля:", buttons)


def ask_size(token: str, chat_id: int) -> None:
    st = STATE.get(chat_id, {})
    sv = SERVICES[st.get("sv", 0)]
    if sv["k"] == "shinomontazh":
        car_type = st.get("car_type")
        if not car_type:
            ask_car_type(token, chat_id)
            return
        radii = next((sizes for _, key, sizes in SHINO_TYPES if key == car_type), SIZES)
        buttons = keyboard([(f"R{s}", f"shino:{car_type}:{s}") for s in radii], width=5)
        send(chat_id, token, "Выберите диаметр диска:", buttons)
    else:
        buttons = keyboard([(f"R{s}", f"sz:{s}") for s in SIZES], width=5)
        send(chat_id, token, "Диаметр диска:", buttons)


def confirm_color(token: str, chat_id: int) -> None:
    st = STATE.get(chat_id, {})
    colors = paint_colors_for(st.get("paint_type"))
    buttons = keyboard([(c, f"cl:{i}") for i, c in enumerate(colors)], width=1)
    label = "оригинальной" if st.get("paint_type") == 1 else "стандартной"
    send(chat_id, token, f"Выберите цвет ({label} покраски):", buttons)


def ask_paint_type(token: str, chat_id: int) -> None:
    buttons = keyboard([(t, f"ptype:{i}") for i, t in enumerate(PAINT_TYPES)], width=2)
    send(chat_id, token, "Выберите тип покраски:", buttons)


def handle_callback(token: str, chat_id: int, data: str, cb_id: str) -> None:
    try:
        _route_callback(token, chat_id, data)
    except Exception as exc:  # noqa: BLE001
        print(f"[!] callback '{data}' failed: {type(exc).__name__}: {exc}")
        send(chat_id, token, "⚠️ Не удалось рассчитать. Позвоните: " + PHONE,
             [[{"text": "📋 Меню услуг", "callback_data": "restart"}]])
    finally:
        api("answerCallbackQuery", token, callback_query_id=cb_id)


def _route_callback(token: str, chat_id: int, data: str) -> None:
    st = STATE.setdefault(chat_id, {"sv": 0})
    if data.startswith("sv:"):
        st["sv"] = int(data.split(":")[1])
        start_service(token, chat_id)
    elif data.startswith("car:"):
        car_type = data.split(":")[1]
        st["car_type"] = car_type
        if car_type == "gazel":
            send(chat_id, token, quote_text(st))
        else:
            ask_size(token, chat_id)
    elif data.startswith("shino:"):
        # Формат: shino:<car_type>:<radius>, например shino:light:15
        parts = data.split(":")
        if len(parts) < 3:
            raise ValueError(f"bad shino callback: {data}")
        car_type = parts[1]
        size = int(parts[2])
        st["car_type"] = car_type
        st["size"] = size
        send(chat_id, token, quote_text(st))
    elif data.startswith("cnt:"):
        st["count"] = int(data.split(":")[1])
        ask_size(token, chat_id)
    elif data.startswith("sz:"):
        raw = data.split(":")[1]
        st["size"] = None if raw == "no" else int(raw)
        sv = SERVICES[st["sv"]]
        if sv["k"] == "pokraska":
            ask_paint_type(token, chat_id)
        else:
            send(chat_id, token, quote_text(st))
    elif data.startswith("ptype:"):
        st["paint_type"] = int(data.split(":")[1])
        confirm_color(token, chat_id)
    elif data.startswith("cl:"):
        idx = int(data.split(":")[1])
        colors = paint_colors_for(st.get("paint_type"))
        color = colors[idx] if 0 <= idx < len(colors) else "свой"
        st["color"] = color
        if color == "со своим цветом":
            st["color"] = "свой цвет"
        send(chat_id, token, quote_text(st))
    elif data == "restart":
        STATE.pop(chat_id, None)
        handle_message(token, chat_id, "/start")
    elif data == "price":
        send(chat_id, token, build_price_text())



def build_price_text() -> str:
    return html.escape(load_pricelist())


# ------------------------------------------------------------------- main
LOCK_FILE = PROJECT_DIR / "tg_calculator.lock"
_LOCK_HANDLE = None


def acquire_single_instance() -> bool:
    """Защита от второго экземпляра: два поллера getUpdates дают 409 Conflict,
    и бот начинает «молчать» на части кнопок."""
    global _LOCK_HANDLE
    handle = open(LOCK_FILE, "a+")
    try:
        try:
            import msvcrt
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        except ImportError:
            import fcntl
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        handle.close()
        return False
    _LOCK_HANDLE = handle
    return True


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:  # noqa: BLE001
            pass
    token = load_token()
    if not token:
        return 1
    if not acquire_single_instance():
        print("[i] Бот уже запущен в другом процессе — выходим.", flush=True)
        return 0
    print(f"[i] Калькулятор запущен. @ https://t.me/ ... (token len {len(token)})", flush=True)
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