"""Быстрый кэш-слой для PROTECTOR Kassa.

Решает проблему тормозов при чтении тяжёлого .xlsx из папки Яндекс Диска:
 - Локальная SQLite-база в data/cache.db хранит операции и метаданные
 - Кэш автоматически инвалидируется по mtime файла Excel
 - Операции записи сначала буферизуются в SQLite, потом пакетом в Excel
 - st.cache_data обеспечивает мгновенную отрисовку вкладок

Архитектура:
 1. read_operations() — мгновенное чтение из кэша (проверка mtime Excel)
 2. write_operation() — запись в SQLite + отложенная синхронизация в Excel
 3. sync_to_excel() — пакетная запись буферизованных операций в Excel
"""
from __future__ import annotations

import os
import sqlite3
import threading
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

CACHE_VERSION = 1


@dataclass
class CachedOperation:
    """Одна операция из журнала (приход/расход)."""
    
    id: int
    row: int
    date: date
    income_total: float
    expense_total: float
    credit: float
    category: str
    desc: str
    salaries: dict[str, float]
    salary_total: float
    synced: bool  # True = записано в Excel, False = только в буфере


class CacheDB:
    """SQLite-кэш для операций и метаданных."""

    def __init__(self, cache_path: Path) -> None:
        self.cache_path = cache_path
        self.cache_path.parent.mkdir(parents=True, exist_ok=True)
        self._lock = threading.RLock()
        self._init_db()

    def _init_db(self) -> None:
        """Инициализирует схему базы данных."""
        with self._lock:
            conn = sqlite3.connect(str(self.cache_path), check_same_thread=False)
            conn.execute("""
                CREATE TABLE IF NOT EXISTS operations (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    row INTEGER NOT NULL,
                    date TEXT NOT NULL,
                    income_total REAL DEFAULT 0,
                    expense_total REAL DEFAULT 0,
                    credit REAL DEFAULT 0,
                    category TEXT,
                    description TEXT,
                    salary_total REAL DEFAULT 0,
                    synced INTEGER DEFAULT 1,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP
                )
            """)
            conn.execute("""
                CREATE TABLE IF NOT EXISTS salaries (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    operation_id INTEGER NOT NULL,
                    employee TEXT NOT NULL,
                    amount REAL NOT NULL,
                    FOREIGN KEY (operation_id) REFERENCES operations(id) ON DELETE CASCADE
                )
            """)
            conn.execute("""
                CREATE TABLE IF NOT EXISTS metadata (
                    key TEXT PRIMARY KEY,
                    value TEXT,
                    updated_at TEXT DEFAULT CURRENT_TIMESTAMP
                )
            """)
            conn.execute("""
                CREATE INDEX IF NOT EXISTS idx_ops_date ON operations(date DESC)
            """)
            conn.execute("""
                CREATE INDEX IF NOT EXISTS idx_sal_opid ON salaries(operation_id)
            """)
            conn.commit()
            conn.close()

    def get_metadata(self, key: str) -> str | None:
        """Получает значение метаданных."""
        with self._lock:
            conn = sqlite3.connect(str(self.cache_path), check_same_thread=False)
            cur = conn.execute("SELECT value FROM metadata WHERE key = ?", (key,))
            row = cur.fetchone()
            conn.close()
            return row[0] if row else None

    def set_metadata(self, key: str, value: str) -> None:
        """Сохраняет значение метаданных."""
        with self._lock:
            conn = sqlite3.connect(str(self.cache_path), check_same_thread=False)
            conn.execute(
                "INSERT OR REPLACE INTO metadata (key, value, updated_at) VALUES (?, ?, ?)",
                (key, value, datetime.now().isoformat())
            )
            conn.commit()
            conn.close()

    def clear_all(self) -> None:
        """Очищает весь кэш (при инвалидации по mtime)."""
        with self._lock:
            conn = sqlite3.connect(str(self.cache_path), check_same_thread=False)
            conn.execute("DELETE FROM salaries")
            conn.execute("DELETE FROM operations")
            conn.execute("DELETE FROM metadata")
            conn.commit()
            conn.close()

    def load_operations(self) -> list[CachedOperation]:
        """Загружает все операции из кэша."""
        with self._lock:
            conn = sqlite3.connect(str(self.cache_path), check_same_thread=False)
            conn.row_factory = sqlite3.Row
            ops: list[CachedOperation] = []
            
            cur = conn.execute("""
                SELECT id, row, date, income_total, expense_total, credit,
                       category, description, salary_total, synced
                FROM operations
                ORDER BY date DESC, id DESC
            """)
            
            for row in cur.fetchall():
                sal_cur = conn.execute(
                    "SELECT employee, amount FROM salaries WHERE operation_id = ?",
                    (row["id"],)
                )
                salaries = {r["employee"]: float(r["amount"]) for r in sal_cur.fetchall()}
                
                ops.append(CachedOperation(
                    id=row["id"],
                    row=row["row"],
                    date=datetime.fromisoformat(row["date"]).date(),
                    income_total=float(row["income_total"]),
                    expense_total=float(row["expense_total"]),
                    credit=float(row["credit"]),
                    category=row["category"] or "",
                    desc=row["description"] or "",
                    salaries=salaries,
                    salary_total=float(row["salary_total"]),
                    synced=bool(row["synced"]),
                ))
            
            conn.close()
            return ops

    def insert_operation(self, op: dict[str, Any], synced: bool = True) -> int:
        """Добавляет операцию в кэш и возвращает её ID."""
        with self._lock:
            conn = sqlite3.connect(str(self.cache_path), check_same_thread=False)
            
            cur = conn.execute("""
                INSERT INTO operations (row, date, income_total, expense_total, credit,
                                       category, description, salary_total, synced)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                op.get("row", 0),
                op["date"].isoformat() if isinstance(op["date"], (date, datetime)) else str(op["date"]),
                float(op.get("income_total", 0)),
                float(op.get("expense_total", 0)),
                float(op.get("credit", 0)),
                op.get("category", ""),
                op.get("desc", ""),
                float(op.get("salary_total", 0)),
                1 if synced else 0,
            ))
            
            op_id = cur.lastrowid
            
            for name, amount in (op.get("salaries") or {}).items():
                conn.execute(
                    "INSERT INTO salaries (operation_id, employee, amount) VALUES (?, ?, ?)",
                    (op_id, name, float(amount))
                )
            
            conn.commit()
            conn.close()
            return op_id

    def delete_operation(self, op_id: int) -> None:
        """Удаляет операцию из кэша."""
        with self._lock:
            conn = sqlite3.connect(str(self.cache_path), check_same_thread=False)
            conn.execute("DELETE FROM operations WHERE id = ?", (op_id,))
            conn.commit()
            conn.close()


def get_excel_mtime(excel_path: Path) -> float:
    """Возвращает время последней модификации файла Excel."""
    if not excel_path.exists():
        return 0.0
    return excel_path.stat().st_mtime


def rebuild_cache_from_excel(excel_path: Path, cache_db: CacheDB, sheet: str | None = None) -> None:
    """Полностью перестраивает кэш из текущего Excel-файла."""
    cache_db.clear_all()
    
    if not excel_path.exists():
        return
    
    # Импортируем detect_layout из excel_sync.py
    from excel_sync import detect_layout, DATA_START_ROW
    
    wb = load_workbook(excel_path, data_only=True)
    # Безопасный выбор листа: если указанный лист не найден — берём первый
    if sheet and sheet in wb.sheetnames:
        ws = wb[sheet]
    else:
        ws = wb.worksheets[0]
    layout = detect_layout(ws)
    
    # Определяем надёжный индекс колонки даты
    date_col = layout.get("date")
    if not date_col or date_col < 1:
        date_col = 1  # Fallback на первую колонку
    
    for row_idx in range(DATA_START_ROW, ws.max_row + 1):
        date_cell = ws.cell(row_idx, date_col).value
        if not isinstance(date_cell, (datetime, date)):
            continue
        
        op_date = date_cell.date() if isinstance(date_cell, datetime) else date_cell
        
        # Считаем приход
        income = 0.0
        for role in ("inc_cash", "inc_rs", "inc_card"):
            col = layout.get(role)
            if col:
                val = ws.cell(row_idx, col).value
                if isinstance(val, (int, float)):
                    income += float(val)
        
        # Считаем расход
        expense = 0.0
        for role in ("exp_cash", "exp_rs", "exp_card"):
            col = layout.get(role)
            if col:
                val = ws.cell(row_idx, col).value
                if isinstance(val, (int, float)):
                    expense += float(val)
        
        credit_col = layout.get("credit")
        credit = 0.0
        if credit_col:
            cval = ws.cell(row_idx, credit_col).value
            if isinstance(cval, (int, float)):
                credit = float(cval)
        
        category = ""
        if layout.get("category"):
            category = str(ws.cell(row_idx, layout["category"]).value or "")
        
        desc = ""
        if layout.get("desc"):
            desc = str(ws.cell(row_idx, layout["desc"]).value or "")
        
        salaries: dict[str, float] = {}
        for emp_name, emp_col in layout.get("employees", {}).items():
            val = ws.cell(row_idx, emp_col).value
            if isinstance(val, (int, float)) and val > 0:
                salaries[emp_name] = float(val)
        
        salary_total = sum(salaries.values())
        
        cache_db.insert_operation({
            "row": row_idx,
            "date": op_date,
            "income_total": round(income, 2),
            "expense_total": round(expense, 2),
            "credit": round(credit, 2),
            "category": category,
            "desc": desc,
            "salaries": salaries,
            "salary_total": round(salary_total, 2),
        }, synced=True)
    
    wb.close()
    cache_db.set_metadata("excel_mtime", str(get_excel_mtime(excel_path)))
    cache_db.set_metadata("cache_version", str(CACHE_VERSION))


def get_cached_operations(excel_path: Path, cache_path: Path, sheet: str | None = None) -> list[dict[str, Any]]:
    """Получает операции из кэша, автоматически обновляя при изменении Excel."""
    cache_db = CacheDB(cache_path)
    
    current_mtime = get_excel_mtime(excel_path)
    cached_mtime = cache_db.get_metadata("excel_mtime")
    cached_version = cache_db.get_metadata("cache_version")
    
    # Инвалидация кэша при изменении файла или версии
    if (cached_mtime is None 
        or abs(float(cached_mtime) - current_mtime) > 0.1
        or cached_version != str(CACHE_VERSION)):
        rebuild_cache_from_excel(excel_path, cache_db, sheet)
    
    ops = cache_db.load_operations()
    
    # Преобразуем в формат словарей для совместимости с существующим кодом
    return [
        {
            "row": op.row,
            "date": op.date,
            "income_total": op.income_total,
            "expense_total": op.expense_total,
            "credit": op.credit,
            "category": op.category,
            "desc": op.desc,
            "salaries": op.salaries,
            "salary_total": op.salary_total,
        }
        for op in ops
    ]


__all__ = [
    "CacheDB",
    "CachedOperation",
    "get_cached_operations",
    "rebuild_cache_from_excel",
    "get_excel_mtime",
]
