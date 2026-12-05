"""SQLite-хранилище студии PROTECTOR.

Все денежные операции хранятся в локальной базе. Excel является сменной
ведомостью: его всегда можно полностью пересобрать из этих данных.
"""
from __future__ import annotations

import os
import sqlite3
import threading
import uuid
from contextlib import contextmanager
from datetime import date as date_cls
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable

PROJECT_DIR = Path(__file__).resolve().parent

PAYMENT_METHODS = ["Наличные", "Безнал (перевод)", "Терминал (карта)", "Расчётный счёт"]
WORK_TYPES = [
    "Покраска",
    "Алмазная проточка",
    "Шиномонтаж",
    "Вывешивание",
    "Димет / Аргон",
    "Правка геометрии",
    "Вулкан",
]
SALARY_TYPES = {"percent": "Процент от этапа", "fixed": "Фиксированная ставка"}

# --------------------------------------------------------------------------
# Прайс-лист PROTECTOR. Единый источник истины для интерфейса и AI.
# (категория, услуга, вариант, размер, цена, примечание, описание, единица)
# --------------------------------------------------------------------------
_POWDER_SIZES = [
    ("R13–R14", 9000, 10000),
    ("R15", 11500, 13000),
    ("R16", 12500, 14500),
    ("R17", 14500, 16500),
    ("R18", 16000, 18500),
    ("R19", 17000, 20500),
    ("R20", 19000, 22000),
    ("R21", 20500, 24500),
    ("R22", 21500, 26500),
    ("R23", 22500, 28000),
    ("MOTO", 8000, 10000),
]
_DIAMOND_SIZES = [
    ("R13", 4000, 4500),
    ("R14", 4000, 4500),
    ("R15", 4500, 5500),
    ("R16", 5500, 6500),
    ("R17", 6000, 7500),
    ("R18", 6500, 8500),
    ("R19", 7500, 9500),
    ("R20", 8500, 10500),
    ("R21", 9500, 11500),
    ("R22", 10500, 12500),
    ("R23", 12000, 13500),
]
_SANDBLAST_SIZES = [
    ("R13–R14", 2500),
    ("R15", 3000),
    ("R16", 3500),
    ("R17", 3800),
    ("R18", 4200),
    ("R19", 4500),
    ("R20", 5000),
    ("R21", 5500),
    ("R22", 6000),
    ("MOTO", 2000),
]
_GEOMETRY_SIZES = [
    ("R13", 700),
    ("R14", 800),
    ("R15", 900),
    ("R16", 1000),
    ("R17", 1200),
    ("R18", 1500),
    ("R19", 1700),
    ("R20", 2000),
    ("R21", 2500),
]
_TIRE_SIZES = [
    ("R13–R14", 1600, 2600),
    ("R15", 1900, 2600),
    ("R16", 2000, 2600),
    ("R17", 2400, 3200),
    ("R18", 3000, 3200),
    ("R19", 3300, 3800),
    ("R20–R22", 3800, 4400),
]


def _price_rows() -> list[tuple[str, str, str, str, float, str, str, str, int]]:
    rows: list[tuple[str, str, str, str, float, str, str, str, int]] = []
    order = 10
    powder_description = (
        "В комплект входят пескоструйная очистка, обезжиривание, грунт, "
        "порошковая краска и лак. Гарантия 2 года."
    )
    for size, standard, original in _POWDER_SIZES:
        for variant, price in (("Стандарт", standard), ("Оригинал", original)):
            rows.append(
                (
                    "Порошковая покраска",
                    "Порошковая покраска комплекта 4 дисков",
                    variant,
                    size,
                    float(price),
                    "",
                    powder_description,
                    "комплект",
                    order,
                )
            )
            order += 1

    for size, one_wide, mixed_wide in _DIAMOND_SIZES:
        for variant, price in (("Одноширокие", one_wide), ("Разноширокие", mixed_wide)):
            rows.append(
                (
                    "Алмазная проточка",
                    "Алмазная проточка комплекта",
                    variant,
                    size,
                    float(price),
                    "",
                    "Восстановление кромки и плоскости диска на алмазном станке.",
                    "комплект",
                    order,
                )
            )
            order += 1

    for size, price in _SANDBLAST_SIZES:
        rows.append(
            (
                "Пескоструйная очистка",
                "Пескоструйная очистка комплекта",
                "Комплект",
                size,
                float(price),
                "",
                "Подготовка дисков перед покраской или проточкой.",
                "комплект",
                order,
            )
        )
        order += 1

    extras = [
        ("Ремонт сколов и задиров", "—", "", 500, "от", "от 500 ₽", "1 услуга"),
        ("Сварочные работы (аргон / димет)", "—", "", 700, "", "", "1 операция"),
        ("Комплексный шиномонтаж", "—", "", 1000, "от", "от 1 000 ₽", "1 автомобиль"),
        ("Полировка дисков", "—", "", 1500, "от", "от 1 500 ₽", "комплект"),
        ("Вывешивание автомобиля", "—", "", 500, "от", "от 500 ₽", "1 автомобиль"),
    ]
    for service, variant, size, price, note, description, unit in extras:
        rows.append(
            (
                "Доп. услуги",
                service,
                variant,
                size,
                float(price),
                note,
                description,
                unit,
                order,
            )
        )
        order += 1

    for size, price in _GEOMETRY_SIZES:
        rows.append(
            (
                "Правка геометрии",
                "Правка геометрии литых дисков",
                "Литой диск",
                size,
                float(price),
                "от",
                f"Правка геометрии литого диска {size} — от {price:,} ₽".replace(",", " "),
                "1 диск",
                order,
            )
        )
        order += 1

    for size, passenger, crossover in _TIRE_SIZES:
        for variant, price in (("Легковые", passenger), ("Кроссоверы", crossover)):
            rows.append(
                (
                    "Бережный шиномонтаж",
                    "Комплекс 4 колеса",
                    variant,
                    size,
                    float(price),
                    "",
                    "Снятие, монтаж, балансировка и бережная работа с диском.",
                    "комплект",
                    order,
                )
            )
            order += 1

    rows.append(
        (
            "Бережный шиномонтаж",
            "Надбавка за низкий профиль",
            "—",
            "Профиль меньше 45",
            150.0,
            "+",
            "Доплата к стоимости комплекса при профиле меньше 45.",
            "надбавка",
            order,
        )
    )
    order += 1
    rows.append(
        (
            "Бережный шиномонтаж",
            "Раскатка штампованных дисков",
            "—",
            "R14–R16",
            500.0,
            "",
            "Раскатка штампованных дисков R14–R16.",
            "1 диск",
            order,
        )
    )
    order += 1

    tire_repairs = [
        ("Жгут", "", 300, "", "", "Ремонт покрышки жгутом."),
        ("Заплатка", "", 450, "от", "от 450 ₽", "Установка заплатки."),
        ("Кордовая заплатка", "", 600, "от", "от 600 ₽", "Кордовый ремонт покрышки."),
        (
            "Боковой порез",
            "",
            800,
            "от",
            "от 800 до 3 000 ₽",
            "Ремонт бокового пореза — от 800 до 3 000 ₽, после осмотра.",
        ),
    ]
    for service, size, price, note, description, _ in tire_repairs:
        rows.append(
            (
                "Ремонт покрышек",
                service,
                "—",
                size,
                float(price),
                note,
                description,
                "1 покрышка",
                order,
            )
        )
        order += 1
    return rows


DEFAULT_MASTERS = [
    ("Мастер покраски", "Порошковая покраска", "percent", 40.0),
    ("Мастер проточки", "Алмазная проточка", "percent", 35.0),
    ("Мастер шиномонтажа", "Шиномонтаж", "percent", 30.0),
    ("Мастер по металлу", "Сварка / правка", "fixed", 1200.0),
]


SCHEMA = """
CREATE TABLE IF NOT EXISTS masters (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL UNIQUE,
    specialization TEXT NOT NULL DEFAULT '',
    salary_type TEXT NOT NULL DEFAULT 'percent' CHECK(salary_type IN ('percent','fixed')),
    salary_value REAL NOT NULL DEFAULT 0,
    active INTEGER NOT NULL DEFAULT 1,
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS income_records (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    operation_id TEXT NOT NULL UNIQUE,
    date TEXT NOT NULL,
    client TEXT NOT NULL,
    car TEXT NOT NULL DEFAULT '',
    order_description TEXT NOT NULL DEFAULT '',
    amount REAL NOT NULL CHECK(amount >= 0),
    payment_method TEXT NOT NULL,
    comment TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS salary_entries (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    operation_id TEXT NOT NULL,
    income_id INTEGER NOT NULL,
    date TEXT NOT NULL,
    work_type TEXT NOT NULL,
    master_id INTEGER,
    master_name TEXT NOT NULL,
    stage_amount REAL NOT NULL DEFAULT 0,
    salary_type TEXT NOT NULL DEFAULT 'percent',
    salary_rate REAL NOT NULL DEFAULT 0,
    amount REAL NOT NULL DEFAULT 0,
    manual_override INTEGER NOT NULL DEFAULT 0,
    note TEXT NOT NULL DEFAULT '',
    sort_order INTEGER NOT NULL DEFAULT 0,
    FOREIGN KEY(operation_id) REFERENCES income_records(operation_id) ON DELETE CASCADE,
    FOREIGN KEY(income_id) REFERENCES income_records(id) ON DELETE CASCADE,
    FOREIGN KEY(master_id) REFERENCES masters(id) ON DELETE SET NULL
);

CREATE TABLE IF NOT EXISTS price_list (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    category TEXT NOT NULL,
    service TEXT NOT NULL,
    variant TEXT NOT NULL DEFAULT '',
    size TEXT NOT NULL DEFAULT '',
    price REAL NOT NULL DEFAULT 0,
    price_note TEXT NOT NULL DEFAULT '',
    description TEXT NOT NULL DEFAULT '',
    unit TEXT NOT NULL DEFAULT '',
    sort_order INTEGER NOT NULL DEFAULT 0,
    updated_at TEXT NOT NULL,
    UNIQUE(category, service, variant, size)
);

CREATE TABLE IF NOT EXISTS chat_sessions (
    id TEXT PRIMARY KEY,
    channel TEXT NOT NULL DEFAULT 'web',
    client_name TEXT NOT NULL DEFAULT '',
    title TEXT NOT NULL DEFAULT 'Новый диалог',
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS chat_messages (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    session_id TEXT NOT NULL,
    role TEXT NOT NULL,
    content TEXT NOT NULL,
    created_at TEXT NOT NULL,
    FOREIGN KEY(session_id) REFERENCES chat_sessions(id) ON DELETE CASCADE
);

CREATE TABLE IF NOT EXISTS bookings (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    session_id TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL,
    name TEXT NOT NULL DEFAULT '',
    phone TEXT NOT NULL DEFAULT '',
    car TEXT NOT NULL DEFAULT '',
    radius TEXT NOT NULL DEFAULT '',
    service TEXT NOT NULL DEFAULT '',
    preferred_date TEXT NOT NULL DEFAULT '',
    comment TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'new',
    notified INTEGER NOT NULL DEFAULT 0,
    notification_error TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS notification_log (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    created_at TEXT NOT NULL,
    channel TEXT NOT NULL,
    target TEXT NOT NULL DEFAULT '',
    kind TEXT NOT NULL DEFAULT '',
    payload TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT '',
    error TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS sync_state (
    id INTEGER PRIMARY KEY CHECK(id = 1),
    dirty INTEGER NOT NULL DEFAULT 1,
    last_sync_at TEXT NOT NULL DEFAULT '',
    last_error TEXT NOT NULL DEFAULT '',
    workbook_path TEXT NOT NULL DEFAULT ''
);

CREATE INDEX IF NOT EXISTS idx_income_date ON income_records(date);
CREATE INDEX IF NOT EXISTS idx_salary_operation ON salary_entries(operation_id);
CREATE INDEX IF NOT EXISTS idx_salary_date ON salary_entries(date);
CREATE INDEX IF NOT EXISTS idx_chat_messages_session ON chat_messages(session_id);
"""


def now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def today_iso() -> str:
    return date_cls.today().isoformat()


def month_start_iso() -> str:
    today = date_cls.today()
    return today.replace(day=1).isoformat()


def _money(value: float) -> str:
    return f"{value:,.0f}".replace(",", " ")


def salary_preview(
    salary_type: str,
    salary_value: float,
    stage_amount: float,
    manual_amount: float | None = None,
) -> float:
    """Расчёт ЗП по правилам мастера. Ручная сумма имеет приоритет."""
    if manual_amount is not None and manual_amount >= 0:
        return round(float(manual_amount), 2)
    if salary_type == "fixed":
        return round(float(salary_value), 2)
    return round(max(0.0, float(stage_amount)) * float(salary_value) / 100.0, 2)


class Database:
    def __init__(self, path: str | Path | None = None) -> None:
        self.path = Path(path or os.environ.get("PROTECTOR_DB") or PROJECT_DIR / "protector.db")
        self.path = self.path.expanduser().resolve()
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self._lock = threading.RLock()
        self.initialize()

    @contextmanager
    def connection(self):
        conn = sqlite3.connect(str(self.path), timeout=30.0)
        conn.row_factory = sqlite3.Row
        try:
            conn.execute("PRAGMA foreign_keys = ON")
            conn.execute("PRAGMA busy_timeout = 30000")
            conn.execute("PRAGMA journal_mode = WAL")
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def initialize(self) -> None:
        with self.connection() as conn:
            conn.executescript(SCHEMA)
            conn.execute(
                "INSERT OR IGNORE INTO sync_state (id, dirty) VALUES (1, 1)"
            )
        self.seed_defaults()

    def seed_defaults(self) -> None:
        stamp = now_iso()
        with self._lock, self.connection() as conn:
            for category, service, variant, size, price, note, description, unit, order in _price_rows():
                conn.execute(
                    """
                    INSERT OR IGNORE INTO price_list
                    (category, service, variant, size, price, price_note, description,
                     unit, sort_order, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (category, service, variant, size, price, note, description, unit, order, stamp),
                )
            count = conn.execute("SELECT COUNT(*) AS n FROM masters").fetchone()["n"]
            if count == 0:
                for name, specialization, salary_type, value in DEFAULT_MASTERS:
                    conn.execute(
                        """
                        INSERT INTO masters
                        (name, specialization, salary_type, salary_value, active, created_at)
                        VALUES (?, ?, ?, ?, 1, ?)
                        """,
                        (name, specialization, salary_type, value, stamp),
                    )

    # ------------------------------------------------------------- masters
    def list_masters(self, active_only: bool = False) -> list[dict[str, Any]]:
        query = "SELECT * FROM masters"
        params: tuple[Any, ...] = ()
        if active_only:
            query += " WHERE active = 1"
        query += " ORDER BY active DESC, name COLLATE NOCASE"
        with self.connection() as conn:
            return [dict(row) for row in conn.execute(query, params).fetchall()]

    def get_master(self, master_id: int) -> dict[str, Any] | None:
        with self.connection() as conn:
            row = conn.execute("SELECT * FROM masters WHERE id = ?", (master_id,)).fetchone()
            return dict(row) if row else None

    def add_master(
        self,
        name: str,
        specialization: str = "",
        salary_type: str = "percent",
        salary_value: float = 0,
    ) -> int:
        name = name.strip()
        if not name:
            raise ValueError("Имя мастера не может быть пустым")
        if salary_type not in SALARY_TYPES:
            raise ValueError("Неверный тип ставки")
        with self._lock, self.connection() as conn:
            cur = conn.execute(
                """
                INSERT INTO masters (name, specialization, salary_type, salary_value, active, created_at)
                VALUES (?, ?, ?, ?, 1, ?)
                """,
                (name, specialization.strip(), salary_type, float(salary_value), now_iso()),
            )
            return int(cur.lastrowid)

    def update_master(self, master_id: int, **fields: Any) -> None:
        allowed = {"name", "specialization", "salary_type", "salary_value", "active"}
        data = {key: fields[key] for key in allowed if key in fields}
        if not data:
            return
        if "salary_type" in data and data["salary_type"] not in SALARY_TYPES:
            raise ValueError("Неверный тип ставки")
        if "name" in data:
            data["name"] = str(data["name"]).strip()
            if not data["name"]:
                raise ValueError("Имя мастера не может быть пустым")
        assignments = ", ".join(f"{key} = ?" for key in data)
        with self._lock, self.connection() as conn:
            conn.execute(
                f"UPDATE masters SET {assignments} WHERE id = ?",
                (*data.values(), master_id),
            )

    def master_usage_count(self, master_id: int) -> int:
        with self.connection() as conn:
            row = conn.execute(
                "SELECT COUNT(*) AS n FROM salary_entries WHERE master_id = ?", (master_id,)
            ).fetchone()
            return int(row["n"])

    def delete_master(self, master_id: int) -> bool:
        """Удаляет неиспользованного мастера; используемого — деактивирует."""
        with self._lock:
            if self.master_usage_count(master_id):
                self.update_master(master_id, active=0)
                return False
            with self.connection() as conn:
                conn.execute("DELETE FROM masters WHERE id = ?", (master_id,))
            return True

    # ----------------------------------------------------------- price list
    def list_price_items(
        self, category: str | None = None, search: str | None = None
    ) -> list[dict[str, Any]]:
        query = "SELECT * FROM price_list WHERE 1=1"
        params: list[Any] = []
        if category and category != "Все категории":
            query += " AND category = ?"
            params.append(category)
        if search:
            query += " AND (service LIKE ? OR variant LIKE ? OR size LIKE ? OR category LIKE ?)"
            needle = f"%{search.strip()}%"
            params.extend([needle, needle, needle, needle])
        query += " ORDER BY sort_order, category, service, variant, size"
        with self.connection() as conn:
            return [dict(row) for row in conn.execute(query, params).fetchall()]

    def price_categories(self) -> list[str]:
        with self.connection() as conn:
            rows = conn.execute(
                "SELECT DISTINCT category FROM price_list ORDER BY category"
            ).fetchall()
            return [row["category"] for row in rows]

    def get_price_item(self, item_id: int) -> dict[str, Any] | None:
        with self.connection() as conn:
            row = conn.execute("SELECT * FROM price_list WHERE id = ?", (item_id,)).fetchone()
            return dict(row) if row else None

    def update_price_item(self, item_id: int, **fields: Any) -> None:
        allowed = {
            "category",
            "service",
            "variant",
            "size",
            "price",
            "price_note",
            "description",
            "unit",
            "sort_order",
        }
        data = {key: fields[key] for key in allowed if key in fields}
        if "price" in data:
            data["price"] = max(0.0, float(data["price"]))
        if not data:
            return
        data["updated_at"] = now_iso()
        assignments = ", ".join(f"{key} = ?" for key in data)
        with self._lock, self.connection() as conn:
            conn.execute(
                f"UPDATE price_list SET {assignments} WHERE id = ?",
                (*data.values(), item_id),
            )

    def add_price_item(
        self,
        category: str,
        service: str,
        variant: str = "",
        size: str = "",
        price: float = 0,
        price_note: str = "",
        description: str = "",
        unit: str = "",
    ) -> int:
        category, service = category.strip(), service.strip()
        if not category or not service:
            raise ValueError("Категория и услуга обязательны")
        with self._lock, self.connection() as conn:
            max_order = conn.execute(
                "SELECT COALESCE(MAX(sort_order), 0) AS n FROM price_list"
            ).fetchone()["n"]
            cur = conn.execute(
                """
                INSERT INTO price_list
                (category, service, variant, size, price, price_note, description,
                 unit, sort_order, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    category,
                    service,
                    variant.strip(),
                    size.strip(),
                    max(0.0, float(price)),
                    price_note.strip(),
                    description.strip(),
                    unit.strip(),
                    int(max_order) + 10,
                    now_iso(),
                ),
            )
            return int(cur.lastrowid)

    def delete_price_item(self, item_id: int) -> None:
        with self._lock, self.connection() as conn:
            conn.execute("DELETE FROM price_list WHERE id = ?", (item_id,))

    # -------------------------------------------------------------- income
    def _next_operation_id(self, conn: sqlite3.Connection, op_date: str) -> str:
        compact = op_date.replace("-", "")
        prefix = f"OP-{compact}-"
        row = conn.execute(
            "SELECT operation_id FROM income_records WHERE operation_id LIKE ? ORDER BY id DESC LIMIT 1",
            (prefix + "%",),
        ).fetchone()
        number = 1
        if row:
            try:
                number = int(row["operation_id"].rsplit("-", 1)[1]) + 1
            except (ValueError, IndexError):
                number = 1
        return f"{prefix}{number:03d}"

    @staticmethod
    def _normalise_date(value: str | date_cls) -> str:
        if isinstance(value, date_cls):
            return value.isoformat()
        parsed = date_cls.fromisoformat(str(value))
        return parsed.isoformat()

    def create_operation(
        self,
        *,
        date: str | date_cls,
        client: str,
        car: str,
        order_description: str,
        amount: float,
        payment_method: str,
        comment: str = "",
        stages: Iterable[dict[str, Any]],
    ) -> dict[str, Any]:
        op_date = self._normalise_date(date)
        client = (client or "").strip()
        if not client:
            raise ValueError("Укажите клиента")
        amount = round(float(amount), 2)
        if amount < 0:
            raise ValueError("Сумма прихода не может быть отрицательной")
        if payment_method not in PAYMENT_METHODS:
            raise ValueError("Неверный способ оплаты")
        stage_list = list(stages)
        if not stage_list:
            raise ValueError("Добавьте хотя бы один этап работ")
        stamp = now_iso()
        with self._lock, self.connection() as conn:
            operation_id = self._next_operation_id(conn, op_date)
            cur = conn.execute(
                """
                INSERT INTO income_records
                (operation_id, date, client, car, order_description, amount,
                 payment_method, comment, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    operation_id,
                    op_date,
                    client,
                    (car or "").strip(),
                    (order_description or "").strip(),
                    amount,
                    payment_method,
                    (comment or "").strip(),
                    stamp,
                    stamp,
                ),
            )
            income_id = int(cur.lastrowid)
            self._insert_salary_entries(conn, operation_id, income_id, op_date, stage_list)
            conn.execute("UPDATE sync_state SET dirty = 1 WHERE id = 1")
        result = self.get_operation(operation_id)
        assert result is not None
        return result

    def _insert_salary_entries(
        self,
        conn: sqlite3.Connection,
        operation_id: str,
        income_id: int,
        op_date: str,
        stages: list[dict[str, Any]],
    ) -> None:
        for index, stage in enumerate(stages):
            master_id = stage.get("master_id")
            master = None
            if master_id not in (None, ""):
                row = conn.execute(
                    "SELECT * FROM masters WHERE id = ?", (int(master_id),)
                ).fetchone()
                master = dict(row) if row else None
            master_name = (stage.get("master_name") or (master or {}).get("name") or "").strip()
            if not master_name:
                raise ValueError(f"Для этапа {index + 1} не выбран мастер")
            work_type = (stage.get("work_type") or "").strip()
            if not work_type:
                raise ValueError(f"Для этапа {index + 1} не выбран вид работ")
            stage_amount = round(max(0.0, float(stage.get("stage_amount") or 0)), 2)
            salary_type = stage.get("salary_type") or (master or {}).get("salary_type") or "percent"
            salary_rate = float(
                stage.get("salary_rate")
                if stage.get("salary_rate") is not None
                else (master or {}).get("salary_value", 0)
            )
            manual_override = bool(stage.get("manual_override"))
            if manual_override and stage.get("amount") is not None:
                salary_amount = round(max(0.0, float(stage.get("amount"))), 2)
            else:
                salary_amount = salary_preview(salary_type, salary_rate, stage_amount)
            conn.execute(
                """
                INSERT INTO salary_entries
                (operation_id, income_id, date, work_type, master_id, master_name,
                 stage_amount, salary_type, salary_rate, amount, manual_override,
                 note, sort_order)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    operation_id,
                    income_id,
                    op_date,
                    work_type,
                    int(master_id) if master_id not in (None, "") else None,
                    master_name,
                    stage_amount,
                    salary_type,
                    salary_rate,
                    salary_amount,
                    int(manual_override),
                    (stage.get("note") or "").strip(),
                    index,
                ),
            )

    def get_operation(self, operation_id: str) -> dict[str, Any] | None:
        with self.connection() as conn:
            row = conn.execute(
                "SELECT * FROM income_records WHERE operation_id = ?", (operation_id,)
            ).fetchone()
            if not row:
                return None
            result = dict(row)
            salaries = conn.execute(
                "SELECT * FROM salary_entries WHERE operation_id = ? ORDER BY sort_order, id",
                (operation_id,),
            ).fetchall()
            result["salaries"] = [dict(item) for item in salaries]
            return result

    def update_operation(
        self,
        operation_id: str,
        *,
        date: str | date_cls,
        client: str,
        car: str,
        order_description: str,
        amount: float,
        payment_method: str,
        comment: str = "",
        stages: Iterable[dict[str, Any]],
    ) -> dict[str, Any]:
        op_date = self._normalise_date(date)
        client = (client or "").strip()
        if not client:
            raise ValueError("Укажите клиента")
        if payment_method not in PAYMENT_METHODS:
            raise ValueError("Неверный способ оплаты")
        stage_list = list(stages)
        if not stage_list:
            raise ValueError("Добавьте хотя бы один этап работ")
        with self._lock, self.connection() as conn:
            row = conn.execute(
                "SELECT id FROM income_records WHERE operation_id = ?", (operation_id,)
            ).fetchone()
            if not row:
                raise ValueError("Операция не найдена")
            income_id = int(row["id"])
            conn.execute(
                """
                UPDATE income_records
                SET date = ?, client = ?, car = ?, order_description = ?, amount = ?,
                    payment_method = ?, comment = ?, updated_at = ?
                WHERE operation_id = ?
                """,
                (
                    op_date,
                    client,
                    (car or "").strip(),
                    (order_description or "").strip(),
                    round(float(amount), 2),
                    payment_method,
                    (comment or "").strip(),
                    now_iso(),
                    operation_id,
                ),
            )
            conn.execute("DELETE FROM salary_entries WHERE operation_id = ?", (operation_id,))
            self._insert_salary_entries(conn, operation_id, income_id, op_date, stage_list)
            conn.execute("UPDATE sync_state SET dirty = 1 WHERE id = 1")
        result = self.get_operation(operation_id)
        assert result is not None
        return result

    def delete_operation(self, operation_id: str) -> bool:
        with self._lock, self.connection() as conn:
            cur = conn.execute(
                "DELETE FROM income_records WHERE operation_id = ?", (operation_id,)
            )
            conn.execute(
                "DELETE FROM salary_entries WHERE operation_id = ?", (operation_id,)
            )
            conn.execute("UPDATE sync_state SET dirty = 1 WHERE id = 1")
            return cur.rowcount > 0

    def list_operations(
        self,
        start: str | date_cls | None = None,
        end: str | date_cls | None = None,
        search: str = "",
        limit: int = 500,
    ) -> list[dict[str, Any]]:
        conditions = ["1=1"]
        params: list[Any] = []
        if start:
            conditions.append("i.date >= ?")
            params.append(self._normalise_date(start))
        if end:
            conditions.append("i.date <= ?")
            params.append(self._normalise_date(end))
        if search.strip():
            needle = f"%{search.strip()}%"
            conditions.append(
                "(i.client LIKE ? OR i.car LIKE ? OR i.order_description LIKE ? OR i.operation_id LIKE ?)"
            )
            params.extend([needle, needle, needle, needle])
        params.append(int(limit))
        query = f"""
            SELECT i.* FROM income_records i
            WHERE {' AND '.join(conditions)}
            ORDER BY i.date DESC, i.id DESC
            LIMIT ?
        """
        with self.connection() as conn:
            operations = [dict(row) for row in conn.execute(query, params).fetchall()]
            if not operations:
                return []
            ids = [item["operation_id"] for item in operations]
            placeholders = ",".join("?" for _ in ids)
            salaries = conn.execute(
                f"""
                SELECT * FROM salary_entries
                WHERE operation_id IN ({placeholders})
                ORDER BY sort_order, id
                """,
                ids,
            ).fetchall()
            grouped: dict[str, list[dict[str, Any]]] = {item: [] for item in ids}
            for salary in salaries:
                grouped[salary["operation_id"]].append(dict(salary))
            for item in operations:
                item["salaries"] = grouped[item["operation_id"]]
            return operations

    # ------------------------------------------------------------- summary
    def summary(self, start: str | date_cls, end: str | date_cls) -> dict[str, Any]:
        start_date = self._normalise_date(start)
        end_date = self._normalise_date(end)
        with self.connection() as conn:
            income_row = conn.execute(
                """
                SELECT COALESCE(SUM(amount), 0) AS total, COUNT(*) AS operations,
                       COALESCE(AVG(amount), 0) AS average
                FROM income_records WHERE date BETWEEN ? AND ?
                """,
                (start_date, end_date),
            ).fetchone()
            salary_row = conn.execute(
                """
                SELECT COALESCE(SUM(s.amount), 0) AS total, COUNT(*) AS entries
                FROM salary_entries s
                JOIN income_records i ON i.operation_id = s.operation_id
                WHERE i.date BETWEEN ? AND ?
                """,
                (start_date, end_date),
            ).fetchone()
            by_payment = [
                dict(row)
                for row in conn.execute(
                    """
                    SELECT payment_method, COALESCE(SUM(amount), 0) AS total, COUNT(*) AS operations
                    FROM income_records WHERE date BETWEEN ? AND ?
                    GROUP BY payment_method ORDER BY total DESC
                    """,
                    (start_date, end_date),
                ).fetchall()
            ]
            by_master = [
                dict(row)
                for row in conn.execute(
                    """
                    SELECT s.master_name, COALESCE(SUM(s.amount), 0) AS total,
                           COUNT(*) AS entries
                    FROM salary_entries s
                    JOIN income_records i ON i.operation_id = s.operation_id
                    WHERE i.date BETWEEN ? AND ?
                    GROUP BY s.master_name ORDER BY total DESC
                    """,
                    (start_date, end_date),
                ).fetchall()
            ]
            by_work = [
                dict(row)
                for row in conn.execute(
                    """
                    SELECT s.work_type, COALESCE(SUM(s.amount), 0) AS total,
                           COUNT(*) AS entries
                    FROM salary_entries s
                    JOIN income_records i ON i.operation_id = s.operation_id
                    WHERE i.date BETWEEN ? AND ?
                    GROUP BY s.work_type ORDER BY total DESC
                    """,
                    (start_date, end_date),
                ).fetchall()
            ]
            total_income = float(income_row["total"] or 0)
            total_salary = float(salary_row["total"] or 0)
            return {
                "start": start_date,
                "end": end_date,
                "income_total": round(total_income, 2),
                "salary_total": round(total_salary, 2),
                "margin": round(total_income - total_salary, 2),
                "operations": int(income_row["operations"] or 0),
                "average_check": round(float(income_row["average"] or 0), 2),
                "salary_entries": int(salary_row["entries"] or 0),
                "by_payment": by_payment,
                "by_master": by_master,
                "by_work": by_work,
            }

    def dashboard_stats(self) -> dict[str, Any]:
        today = today_iso()
        month_start = month_start_iso()
        today_summary = self.summary(today, today)
        month_summary = self.summary(month_start, today)
        sync = self.get_sync_state()
        return {
            "today_income": today_summary["income_total"],
            "today_operations": today_summary["operations"],
            "month_income": month_summary["income_total"],
            "month_salary": month_summary["salary_total"],
            "month_margin": month_summary["margin"],
            "month_operations": month_summary["operations"],
            "sync_dirty": bool(sync["dirty"]),
            "sync_error": sync["last_error"],
            "sync_at": sync["last_sync_at"],
        }

    # ---------------------------------------------------------------- chats
    def create_chat_session(
        self, channel: str = "web", client_name: str = "", title: str = "Новый диалог"
    ) -> str:
        session_id = uuid.uuid4().hex[:12]
        stamp = now_iso()
        with self._lock, self.connection() as conn:
            conn.execute(
                """
                INSERT INTO chat_sessions (id, channel, client_name, title, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (session_id, channel, client_name, title, stamp, stamp),
            )
        return session_id

    def ensure_chat_session(self, session_id: str | None, channel: str = "web") -> str:
        if not session_id:
            return self.create_chat_session(channel=channel)
        with self.connection() as conn:
            row = conn.execute(
                "SELECT id FROM chat_sessions WHERE id = ?", (session_id,)
            ).fetchone()
        if not row:
            stamp = now_iso()
            with self._lock, self.connection() as conn:
                conn.execute(
                    """
                    INSERT OR IGNORE INTO chat_sessions
                    (id, channel, client_name, title, created_at, updated_at)
                    VALUES (?, ?, '', 'Новый диалог', ?, ?)
                    """,
                    (session_id, channel, stamp, stamp),
                )
        return session_id

    def list_chat_sessions(self, limit: int = 40) -> list[dict[str, Any]]:
        with self.connection() as conn:
            rows = conn.execute(
                """
                SELECT s.*,
                       (SELECT COUNT(*) FROM chat_messages m WHERE m.session_id = s.id) AS messages,
                       (SELECT content FROM chat_messages m WHERE m.session_id = s.id
                        ORDER BY id DESC LIMIT 1) AS last_message
                FROM chat_sessions s
                ORDER BY s.updated_at DESC LIMIT ?
                """,
                (int(limit),),
            ).fetchall()
            return [dict(row) for row in rows]

    def get_chat_messages(self, session_id: str) -> list[dict[str, Any]]:
        with self.connection() as conn:
            rows = conn.execute(
                "SELECT * FROM chat_messages WHERE session_id = ? ORDER BY id",
                (session_id,),
            ).fetchall()
            return [dict(row) for row in rows]

    def add_chat_message(self, session_id: str, role: str, content: str) -> int:
        stamp = now_iso()
        with self._lock, self.connection() as conn:
            cur = conn.execute(
                """
                INSERT INTO chat_messages (session_id, role, content, created_at)
                VALUES (?, ?, ?, ?)
                """,
                (session_id, role, content, stamp),
            )
            conn.execute(
                "UPDATE chat_sessions SET updated_at = ? WHERE id = ?", (stamp, session_id)
            )
            if role == "user":
                row = conn.execute(
                    "SELECT title FROM chat_sessions WHERE id = ?", (session_id,)
                ).fetchone()
                if row and row["title"] == "Новый диалог":
                    title = content.strip().replace("\n", " ")[:60] or "Новый диалог"
                    conn.execute(
                        "UPDATE chat_sessions SET title = ? WHERE id = ?", (title, session_id)
                    )
            return int(cur.lastrowid)

    def delete_chat_session(self, session_id: str) -> None:
        with self._lock, self.connection() as conn:
            conn.execute("DELETE FROM chat_sessions WHERE id = ?", (session_id,))

    def chat_history_for_ai(self, session_id: str, limit: int = 20) -> list[dict[str, str]]:
        with self.connection() as conn:
            rows = conn.execute(
                """
                SELECT role, content FROM chat_messages
                WHERE session_id = ? ORDER BY id DESC LIMIT ?
                """,
                (session_id, int(limit)),
            ).fetchall()
        return [{"role": row["role"], "content": row["content"]} for row in reversed(rows)]

    # ------------------------------------------------------------- bookings
    def add_booking(
        self,
        *,
        session_id: str = "",
        name: str,
        phone: str,
        car: str = "",
        radius: str = "",
        service: str = "",
        preferred_date: str = "",
        comment: str = "",
        notified: bool = False,
        notification_error: str = "",
    ) -> int:
        with self._lock, self.connection() as conn:
            cur = conn.execute(
                """
                INSERT INTO bookings
                (session_id, created_at, name, phone, car, radius, service,
                 preferred_date, comment, status, notified, notification_error)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'new', ?, ?)
                """,
                (
                    session_id,
                    now_iso(),
                    name.strip(),
                    phone.strip(),
                    car.strip(),
                    radius.strip(),
                    service.strip(),
                    preferred_date.strip(),
                    comment.strip(),
                    int(notified),
                    notification_error.strip(),
                ),
            )
            return int(cur.lastrowid)

    def update_booking_notification(
        self, booking_id: int, notified: bool, error: str = ""
    ) -> None:
        with self._lock, self.connection() as conn:
            conn.execute(
                "UPDATE bookings SET notified = ?, notification_error = ? WHERE id = ?",
                (int(notified), error.strip(), booking_id),
            )

    def list_bookings(self, limit: int = 20) -> list[dict[str, Any]]:
        with self.connection() as conn:
            rows = conn.execute(
                "SELECT * FROM bookings ORDER BY id DESC LIMIT ?", (int(limit),)
            ).fetchall()
            return [dict(row) for row in rows]

    def log_notification(
        self,
        channel: str,
        target: str,
        kind: str,
        payload: str,
        status: str,
        error: str = "",
    ) -> None:
        with self._lock, self.connection() as conn:
            conn.execute(
                """
                INSERT INTO notification_log
                (created_at, channel, target, kind, payload, status, error)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (now_iso(), channel, target, kind, payload, status, error),
            )

    # ----------------------------------------------------------- sync state
    def get_sync_state(self) -> dict[str, Any]:
        with self.connection() as conn:
            row = conn.execute("SELECT * FROM sync_state WHERE id = 1").fetchone()
            if not row:
                return {"dirty": 1, "last_sync_at": "", "last_error": "", "workbook_path": ""}
            return dict(row)

    def set_sync_state(
        self,
        *,
        dirty: bool | None = None,
        last_sync_at: str | None = None,
        last_error: str | None = None,
        workbook_path: str | None = None,
    ) -> None:
        with self._lock, self.connection() as conn:
            current = conn.execute("SELECT * FROM sync_state WHERE id = 1").fetchone()
            values = {
                "dirty": int(dirty) if dirty is not None else int(current["dirty"]),
                "last_sync_at": last_sync_at
                if last_sync_at is not None
                else current["last_sync_at"],
                "last_error": last_error if last_error is not None else current["last_error"],
                "workbook_path": workbook_path
                if workbook_path is not None
                else current["workbook_path"],
            }
            conn.execute(
                """
                UPDATE sync_state SET dirty = ?, last_sync_at = ?, last_error = ?, workbook_path = ?
                WHERE id = 1
                """,
                (
                    values["dirty"],
                    values["last_sync_at"],
                    values["last_error"],
                    values["workbook_path"],
                ),
            )

    def backup_database(self, destination: str | Path) -> Path:
        destination = Path(destination)
        destination.parent.mkdir(parents=True, exist_ok=True)
        with self.connection() as source:
            target = sqlite3.connect(str(destination))
            try:
                source.backup(target)
            finally:
                target.close()
        return destination
