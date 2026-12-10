"""AI-менеджер-приёмщик студии «PROTECTOR».

Консультант всегда берёт актуальный прайс из таблицы `price_list`, поэтому
после правки цен в интерфейсе его ответы меняются автоматически.
Поддерживаются два режима:

* ``live`` — запрос к OpenAI-совместимому шлюзу (AI Tunnel / Neurozal);
* ``demo`` — если ключа нет, отвечает встроенный офлайн-сценарий по тем же
  ценам, чтобы касса и запись клиентов работали без интернета.
"""
from __future__ import annotations

import json
import re
import time
from dataclasses import dataclass, field
from typing import Any, Callable, Iterable

from openai import OpenAI

from config_manager import ConfigManager
from database import Database, WORK_TYPES  # noqa: F401  (реэкспорт для UI)

BOOKING_TOOL = {
    "type": "function",
    "function": {
        "name": "create_booking",
        "description": (
            "Сохраняет заявку клиента на услуги студии. Вызывай, когда клиент "
            "согласился записаться и назвал имя и телефон."
        ),
        "parameters": {
            "type": "object",
            "properties": {
                "name": {"type": "string", "description": "Имя клиента"},
                "phone": {"type": "string", "description": "Телефон клиента"},
                "car": {"type": "string", "description": "Автомобиль, например Suzuki Vitara"},
                "radius": {"type": "string", "description": "Радиус дисков, например R19"},
                "service": {
                    "type": "string",
                    "description": "Услуга: порошковая покраска, алмазная проточка, шиномонтаж и т.д.",
                },
                "preferred_date": {
                    "type": "string",
                    "description": "Желаемая дата и время визита, если клиент её назвал",
                },
                "comment": {"type": "string", "description": "Состояние дисков и пожелания"},
            },
            "required": ["name", "phone"],
        },
    },
}

BOOKING_MARKER = re.compile(r"```booking\s*(\{.*?\})\s*```", re.DOTALL | re.IGNORECASE)


@dataclass
class ConsultantReply:
    text: str
    booking: dict[str, Any] | None = None
    mode: str = "demo"
    provider: str = ""
    model: str = ""
    latency: float = 0.0
    error: str = ""

    def as_dict(self) -> dict[str, Any]:
        return {
            "text": self.text,
            "booking": self.booking,
            "mode": self.mode,
            "provider": self.provider,
            "model": self.model,
            "latency": self.latency,
            "error": self.error,
        }


@dataclass
class PriceHit:
    category: str
    service: str
    variant: str
    size: str
    price: float
    note: str
    description: str
    unit: str
    row_id: int = 0


def money(value: float) -> str:
    return f"{value:,.0f}".replace(",", " ") + " ₽"


def _size_key(text: str) -> str:
    return str(text).replace("—", "-").replace("–", "-").strip().upper()


def parse_radius(value: str | int | None) -> int | None:
    if value is None:
        return None
    if isinstance(value, int):
        return value if 10 <= value <= 26 else None
    text = str(value)
    match = re.search(r"[RrРр]\s*(\d{2})\b", text)
    if match:
        radius = int(match.group(1))
        return radius if 10 <= radius <= 26 else None
    # Отдельно стоящее число 13…23 (телефонные группы сюда не попадают).
    for token in re.findall(r"\b(\d{2})\b", text):
        radius = int(token)
        if 13 <= radius <= 23:
            return radius
    return None


def size_matches(size: str, radius: int | None) -> bool:
    if radius is None:
        return False
    raw = _size_key(size)
    if "MOTO" in raw:
        return False
    raw = raw.replace("R", "")
    if "-" in raw:
        try:
            low, high = (int(part) for part in raw.split("-", 1))
        except ValueError:
            return False
        return low <= radius <= high
    try:
        return int(raw) == radius
    except ValueError:
        return False


class PriceBook:
    """Обёртка над прайс-листом с удобным поиском по категориям и размерам."""

    CATEGORY_TITLES = {
        "Порошковая покраска": "Порошковая покраска комплекта 4 дисков",
        "Алмазная проточка": "Алмазная проточка комплекта",
        "Пескоструйная очистка": "Пескоструйная очистка комплекта",
        "Доп. услуги": "Дополнительные услуги реставрации",
        "Правка геометрии": "Правка геометрии литых дисков",
        "Бережный шиномонтаж": "Бережный шиномонтаж",
        "Ремонт покрышек": "Ремонт покрышек",
    }

    def __init__(self, db: Database) -> None:
        self.db = db

    def all(self) -> list[PriceHit]:
        return [
            PriceHit(
                category=row["category"],
                service=row["service"],
                variant=row["variant"],
                size=row["size"],
                price=float(row["price"]),
                note=row["price_note"] or "",
                description=row["description"] or "",
                unit=row["unit"] or "",
                row_id=int(row["id"]),
            )
            for row in self.db.list_price_items()
        ]

    def find(
        self,
        category: str | Iterable[str],
        radius: int | None = None,
        variant: str | None = None,
    ) -> list[PriceHit]:
        categories = {category} if isinstance(category, str) else set(category)
        result = []
        for hit in self.all():
            if hit.category not in categories:
                continue
            if radius is not None and not size_matches(hit.size, radius):
                continue
            if variant and hit.variant.strip().lower() != variant.strip().lower():
                continue
            result.append(hit)
        return result

    def one(
        self,
        category: str,
        radius: int | None = None,
        variant: str | None = None,
        fallback: float | None = None,
    ) -> PriceHit | None:
        hits = self.find(category, radius, variant)
        if hits:
            return hits[0]
        if fallback is None:
            return None
        base = self.find(category, None, variant)
        if base:
            first = base[0]
            return PriceHit(
                category=first.category,
                service=first.service,
                variant=first.variant,
                size=f"R{radius}" if radius else first.size,
                price=fallback,
                note=first.note,
                description=first.description,
                unit=first.unit,
                row_id=first.row_id,
            )
        return None

    def compact_prompt(self) -> str:
        """Сжатый прайс для системного промпта: без повторов служебных текстов."""
        lines: list[str] = []
        grouped: dict[str, dict[str, list[PriceHit]]] = {}
        for hit in self.all():
            grouped.setdefault(hit.category, {}).setdefault(hit.service, []).append(hit)
        for category, services in grouped.items():
            lines.append(f"\n### {category}")
            for service, hits in services.items():
                variants = [hit.variant for hit in hits if hit.variant not in ("", "—")]
                unique_variants = list(dict.fromkeys(variants))
                if len(unique_variants) > 1:
                    for variant in unique_variants:
                        entries = [
                            self._entry(hit) for hit in hits if hit.variant == variant
                        ]
                        lines.append(f"{service} ({variant}): " + "; ".join(entries))
                else:
                    entries = [self._entry(hit) for hit in hits]
                    lines.append(f"{service}: " + "; ".join(entries))
        return "\n".join(lines)

    @staticmethod
    def _entry(hit: PriceHit) -> str:
        price = money(hit.price)
        if hit.note.strip():
            price = f"{hit.note.strip()} {price}"
        label = hit.size.strip()
        if not label or label.lower() == hit.service.lower():
            return price
        return f"{label} — {price}"

    def price_for_work_type(self, work_type: str) -> str:
        mapping = {
            "Покраска": "Порошковая покраска",
            "Алмазная проточка": "Алмазная проточка",
            "Шиномонтаж": "Бережный шиномонтаж",
            "Правка геометрии": "Правка геометрии",
            "Димет / Аргон": "Доп. услуги",
            "Вулкан": "Ремонт покрышек",
        }
        hits = self.find(mapping.get(work_type, "Доп. услуги"))
        if not hits:
            return ""
        cheapest = min(hit.price for hit in hits)
        return money(cheapest)


SYSTEM_TEMPLATE = """Ты — старший мастер-приёмщик студии «{studio_name}» в городе {city}.
Адрес: {address}. Телефон: {phone}. График: {work_hours}. Гарантия на работы: {warranty}.

Твоя роль:
- говорить по-русски, тепло, уверенно и по делу, как опытный приёмщик с 10-летним стажем;
- помочь клиенту понять, какая услуга ему нужна, и назвать точную цену из прайса;
- обязательно уточнить радиус (R13…R23 или MOTO), состояние дисков (сколы, задиры,
  коррозия, биение, грыжа, порез) и что именно нужно: покраска, проточка, правка,
  шиномонтаж;
- не выдумывать цены: используй ТОЛЬКО прайс ниже;
- если клиент готов записаться — уточни имя и телефон и сохрани заявку вызовом
  инструмента create_booking; в ответе подтверди запись и коротко повтори её детали;
- если вопрос не про диски и шины — вежливо верни разговор к услугам студии.

Стиль ответа:
- 3–7 коротких абзацев или маркированный список, без воды и канцелярита;
- цену называй сразу и с единицей измерения (комплект / 1 диск / 1 покрышка);
- если цена «от» — так и говори и объясняй, от чего зависит;
- можно предложить 1 уместную доп. услугу, но без навязывания;
- не используй Markdown-заголовки и эмодзи-простыни, максимум 1–2 аккуратных эмодзи.

Актуальный прайс-лист студии (цены в рублях, комплект = 4 диска):
{price_block}

Примечания:
- покраска комплекта уже включает пескоструй, обезжиривание, грунт, краску и лак;
- «Стандарт» — базовая палитра, «Оригинал» — точное попадание в заводской цвет;
- бережный шиномонтаж: комплект 4 колеса, легковые и кроссоверы, профиль меньше 45 — +150 ₽;
- боковой порез покрышки оценивается после осмотра: 800–3 000 ₽;
- правка геометрии литых дисков — цена за 1 диск;
- итоговую стоимость после осмотра фиксирует мастер-приёмщик.
"""


class AIConsultant:
    def __init__(self, db: Database, config: ConfigManager) -> None:
        self.db = db
        self.config = config
        self.price_book = PriceBook(db)

    # ---------------------------------------------------------------- prompt
    def system_prompt(self) -> str:
        studio = self.config.get("studio", {}) or {}
        return SYSTEM_TEMPLATE.format(
            studio_name=studio.get("name", "PROTECTOR"),
            city=studio.get("city", "Чебоксары"),
            address=studio.get("address", "Мясокомбинатский проезд, 14к1"),
            phone=studio.get("phone", "8 (8352) 59-07-99"),
            work_hours=studio.get("work_hours", "ежедневно, 09:00–20:00"),
            warranty=studio.get("warranty", "2 года"),
            price_block=self.price_book.compact_prompt(),
        )

    # ------------------------------------------------------------------- API
    def _client(self) -> tuple[OpenAI, dict[str, Any]]:
        provider = self.config.provider()
        api_key = str(provider.get("api_key") or "").strip()
        if not api_key:
            raise RuntimeError("Ключ AI-провайдера не задан")
        client = OpenAI(
            api_key=api_key,
            base_url=str(provider.get("base_url") or "https://api.aitunnel.ru/v1"),
            timeout=45.0,
            max_retries=1,
        )
        return client, provider

    @property
    def is_live(self) -> bool:
        try:
            return bool(str(self.config.provider().get("api_key") or "").strip())
        except KeyError:
            return False

    def answer(self, history: list[dict[str, str]], message: str) -> ConsultantReply:
        """Один ход диалога. ``history`` — предыдущие сообщения без системного."""
        if not self.is_live:
            return self._demo_reply(history, message)
        started = time.perf_counter()
        messages = [{"role": "system", "content": self.system_prompt()}]
        for item in history[-16:]:
            role = item.get("role")
            content = (item.get("content") or "").strip()
            if role in {"user", "assistant"} and content:
                messages.append({"role": role, "content": content})
        messages.append({"role": "user", "content": message})
        client, provider = self._client()
        model = str(provider.get("model") or "gemini-3.8-flash")
        temperature = float(self.config.get("ai.temperature", 0.35) or 0.35)
        max_tokens = int(self.config.get("ai.max_tokens", 400) or 400)
        booking: dict[str, Any] | None = None
        try:
            try:
                response = client.chat.completions.create(
                    model=model,
                    messages=messages,
                    temperature=temperature,
                    max_tokens=max_tokens,
                    tools=[BOOKING_TOOL],
                    tool_choice="auto",
                )
            except Exception as exc:  # провайдер без tool-calling
                if self._is_tool_unsupported(exc):
                    response = client.chat.completions.create(
                        model=model,
                        messages=messages,
                        temperature=temperature,
                        max_tokens=max_tokens,
                    )
                else:
                    raise
            choice = response.choices[0]
            text = (choice.message.content or "").strip()
            tool_calls = getattr(choice.message, "tool_calls", None) or []
            for call in tool_calls:
                if getattr(call.function, "name", "") == "create_booking":
                    try:
                        booking = json.loads(call.function.arguments or "{}")
                    except json.JSONDecodeError:
                        booking = None
            if booking is None:
                booking = self._extract_booking(text)
                if booking:
                    text = BOOKING_MARKER.sub("", text).strip()
            return ConsultantReply(
                text=text or "Уточните, пожалуйста, вопрос — помогу с расчётом.",
                booking=booking,
                mode="live",
                provider=str(provider.get("name") or ""),
                model=model,
                latency=round(time.perf_counter() - started, 2),
            )
        except Exception as exc:  # сеть, лимиты, неверный ключ
            fallback = self._demo_reply(history, message)
            fallback.mode = "demo"
            fallback.provider = str(provider.get("name") or "")
            fallback.model = model
            fallback.latency = round(time.perf_counter() - started, 2)
            fallback.error = f"{type(exc).__name__}: {exc}"[:400]
            return fallback

    @staticmethod
    def _is_tool_unsupported(exc: Exception) -> bool:
        text = str(exc).lower()
        markers = ("tool", "function", "unsupported", "not support", "invalid request")
        return any(marker in text for marker in markers)

    @staticmethod
    def _extract_booking(text: str) -> dict[str, Any] | None:
        match = BOOKING_MARKER.search(text or "")
        if not match:
            return None
        try:
            payload = json.loads(match.group(1))
        except json.JSONDecodeError:
            return None
        return payload if isinstance(payload, dict) else None

    # ---------------------------------------------------------------- demo
    def _demo_reply(self, history: list[dict[str, str]], message: str) -> ConsultantReply:
        """Офлайн-сценарий приёмщика: те же цены, что в базе."""
        text = (message or "").strip()
        lowered = text.lower()
        radius = parse_radius(text)
        has_phone = bool(re.search(r"(?:\+7|8)[\s\-()]*\d{3}[\s\-()]*\d{3}[\s\-]*\d{2}[\s\-]*\d{2}", text))
        name = self._extract_name(text)
        booking = None
        if has_phone and name:
            booking = {
                "name": name,
                "phone": re.search(
                    r"(?:\+7|8)[\s\-()]*\d{3}[\s\-()]*\d{3}[\s\-]*\d{2}[\s\-]*\d{2}", text
                ).group(0),
                "radius": f"R{radius}" if radius else "",
                "service": self._detect_service(lowered),
                "comment": text[:200],
            }

        if re.search(r"адрес|где вы|как добраться|находит", lowered):
            studio = self.config.get("studio", {})
            body = (
                f"Мы в {studio.get('city', 'Чебоксарах')}, {studio.get('address', 'Мясокомбинатский проезд, 14к1')}. "
                f"Телефон {studio.get('phone', '8 (8352) 59-07-99')}, работаем "
                f"{studio.get('work_hours', 'ежедневно с 09:00 до 20:00')}.\n\n"
                "Подскажите, что нужно сделать с дисками — покраска, проточка или шиномонтаж, "
                "и я сразу назову цену."
            )
            return ConsultantReply(text=body, booking=booking, mode="demo")

        if re.search(r"шин|грыж|порез|прокол|покрышк|колес", lowered) and not re.search(
            r"покрас|проточк", lowered
        ):
            tire_rad = radius or 16
            passenger = self.price_book.one("Бережный шиномонтаж", tire_rad, "Легковые")
            crossover = self.price_book.one("Бережный шиномонтаж", tire_rad, "Кроссоверы")
            lines = ["По шиномонтажу работаем аккуратно, без спешки — это наш профиль."]
            if passenger:
                lines.append(
                    f"Комплекс на 4 колеса R{tire_rad}: легковые — {money(passenger.price)}"
                    + (f", кроссоверы — {money(crossover.price)}" if crossover else "")
                    + ". Профиль меньше 45 — доплата 150 ₽."
                )
            lines.append(
                "Прокол ремонтируем жгутом за 300 ₽, заплатка — от 450 ₽, "
                "кордовая — от 600 ₽, боковой порез — от 800 до 3 000 ₽ после осмотра."
            )
            lines.append("Скажите радиус и характер повреждения — подскажу точнее и запишу на удобное время.")
            return ConsultantReply(text="\n\n".join(lines), booking=booking, mode="demo")

        if re.search(r"проточ|алмаз|блест|блеск|кромк", lowered):
            rad = radius or 17
            one = self.price_book.one("Алмазная проточка", rad, "Одноширокие")
            mixed = self.price_book.one("Алмазная проточка", rad, "Разноширокие")
            lines = [
                "Алмазная проточка возвращает диску ровную кромку и заводской блеск, "
                "работаем на станке с ЧПУ и даём гарантию 2 года."
            ]
            if one:
                lines.append(
                    f"Комплект R{rad}: одноширокие — {money(one.price)}"
                    + (f", разноширокие — {money(mixed.price)}" if mixed else "")
                    + "."
                )
            lines.append(
                "Перед проточкой смотрим состояние: если есть сколы или задиры, "
                "их лучше заварить — ремонт от 500 ₽, сварка аргон/димет — 700 ₽."
            )
            lines.append("Подскажите радиус и ширину дисков (одноширокие или разноширокие) — рассчитаю точно.")
            return ConsultantReply(text="\n\n".join(lines), booking=booking, mode="demo")

        if re.search(r"правк|геометр|восьмер|яйцо|погнул|биени", lowered):
            rad = radius or 17
            hit = self.price_book.one("Правка геометрии", rad)
            lines = [
                "Геометрию литых дисков правим на стенде с контролем биения — "
                "это дешевле, чем менять диск."
            ]
            if hit:
                lines.append(f"Правка R{rad}: {money(hit.price)} за один диск.")
            lines.append(
                "Если диск сильно деформирован, сначала дефектовка — покажу, что получится "
                "и стоит ли восстанавливать."
            )
            lines.append("Назовите радиус и марку автомобиля — запишу на диагностику.")
            return ConsultantReply(text="\n\n".join(lines), booking=booking, mode="demo")

        if re.search(r"пескостру|очист|коррози|ржав", lowered):
            rad = radius or 16
            hit = self.price_book.one("Пескоструйная очистка", rad)
            lines = ["Пескоструй снимает старую краску и коррозию — это база под покраску."]
            if hit:
                lines.append(f"Комплект R{rad}: {money(hit.price)}.")
            lines.append("Сама покраска считается отдельно, но в неё пескоструй уже включён.")
            return ConsultantReply(text="\n\n".join(lines), booking=booking, mode="demo")

        if re.search(r"цен|стоит|сколько|прайс|расцен", lowered) or radius:
            rad = radius or 17
            standard = self.price_book.one("Порошковая покраска", rad, "Стандарт")
            original = self.price_book.one("Порошковая покраска", rad, "Оригинал")
            diamond = self.price_book.one("Алмазная проточка", rad, "Одноширокие")
            lines = [
                f"По R{rad} смотрите цифры ниже — это цены за комплект из 4 дисков, "
                "в них уже входят пескоструй, обезжиривание, грунт, краска и лак."
            ]
            if standard and original:
                lines.append(
                    f"Порошковая покраска: Стандарт — {money(standard.price)}, "
                    f"Оригинал — {money(original.price)}."
                )
            if diamond:
                lines.append(f"Алмазная проточка комплекта: от {money(diamond.price)}.")
            lines.append(
                "Скажите, что именно нужно — покраска, проточка или шиномонтаж, "
                "и я подберу точный вариант."
            )
            return ConsultantReply(text="\n\n".join(lines), booking=booking, mode="demo")

        if booking:
            return ConsultantReply(
                text=(
                    f"Записал вас, {booking['name']}! Заявка уже у приёмщика студии. "
                    "Мы перезвоним, чтобы подтвердить время."
                ),
                booking=booking,
                mode="demo",
            )

        return ConsultantReply(
            text=(
                "Здравствуйте! Это студия PROTECTOR — реставрация дисков и бережный шиномонтаж "
                "в Чебоксарах, Мясокомбинатский проезд, 14к1.\n\n"
                "Подскажите, пожалуйста: радиус дисков (например R17), что нужно сделать — "
                "покраска, алмазная проточка, правка геометрии или шиномонтаж — "
                "и в каком состоянии диски. Я сразу назову точную цену и запишу на удобное время."
            ),
            booking=booking,
            mode="demo",
        )

    @staticmethod
    def _detect_service(lowered: str) -> str:
        if re.search(r"проточ", lowered):
            return "Алмазная проточка"
        if re.search(r"правк|геометр", lowered):
            return "Правка геометрии"
        if re.search(r"шин|покрыш|колес", lowered):
            return "Шиномонтаж"
        if re.search(r"покрас", lowered):
            return "Порошковая покраска"
        return "Консультация и осмотр"

    @staticmethod
    def _extract_name(text: str) -> str:
        match = re.search(
            r"(?:меня зовут|имя|зовут)\s+([А-ЯЁ][а-яё]+)", text
        )
        if match:
            return match.group(1)
        match = re.search(r"^([А-ЯЁ][а-яё]+)[,.\s]", text)
        return match.group(1) if match else ""


# --------------------------------------------------------------------- fallback
class DemoChat:
    """Совместимый простой интерфейс для тестов и страницы «Тест и Чаты»."""

    def __init__(self, consultant: AIConsultant) -> None:
        self.consultant = consultant

    def send(self, message: str, history: Iterable[dict[str, str]] | None = None) -> ConsultantReply:
        return self.consultant.answer(list(history or []), message)


__all__ = [
    "AIConsultant",
    "ConsultantReply",
    "PriceBook",
    "PriceHit",
    "parse_radius",
    "size_matches",
    "money",
    "BOOKING_TOOL",
    "ConsultantReply",
]
