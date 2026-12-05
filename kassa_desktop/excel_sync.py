"""Безопасная работа с файлом-ведомостью в формате sample_studio.xlsx.

Модуль умеет читать, дописывать и удалять строки, не ломая структуру файла:

* формат файла определяется автоматически по шапке (поддерживаются все
  листы из sample_studio.xlsx — разные варианты колонок прихода/расхода);
* перед каждой записью в папку backups/ кладётся резервная копия;
* если файл открыт в Microsoft Excel (или заблокирован на запись) —
  запись не выполняется и поднимается ExcelFileLockedError;
* запись идёт во временный файл и подменяет основной атомарно;
* при удалении строки восстанавливаются балансовые формулы B/C/C(D).
"""
from __future__ import annotations

import os
import shutil
import threading
from dataclasses import asdict, dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

DEFAULT_FILE = "sample_studio.xlsx"
DATA_START_ROW = 3  # строки 1-2 — шапка, данные начинаются с 3.


class ExcelSyncError(RuntimeError):
    """Базовая ошибка синхронизации с Excel."""


class ExcelFileLockedError(ExcelSyncError):
    """Файл открыт в Excel / заблокирован — записать нельзя."""


CURRENCY_FORMAT = '#,##0'
DATE_FORMAT = "DD.MM.YYYY"
THIN = Side(style="thin", color="D9D2C3")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill("solid", fgColor="20262F")
HDR_FONT = Font(name="Arial", size=9, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Arial", size=9, color="12161C")


def default_path() -> Path:
    return Path(__file__).resolve().parent / DEFAULT_FILE


# ---------------------------------------------------------------- layout


def detect_layout(ws: Any) -> dict[str, Any]:
    """Определяет соответствие колонок ролям по строкам шапки 1-2."""
    max_col = ws.max_column
    r1: dict[int, str] = {}
    r2: dict[int, str] = {}
    for c in range(1, max_col + 1):
        v1 = ws.cell(1, c).value
        v2 = ws.cell(2, c).value
        r1[c] = str(v1).strip() if v1 is not None else ""
        r2[c] = str(v2).strip() if v2 is not None else ""

    layout: dict[str, Any] = {
        "date": 1,
        "cash_balance": None,
        "card_balance": None,
        "rs_balance": None,
        "exp_cash": None,
        "exp_rs": None,
        "exp_card": None,
        "inc_cash": None,
        "inc_rs": None,
        "inc_card": None,
        "credit": None,
        "category": None,
        "desc": None,
        "employees": {},
        "max_data_col": 1,
    }

    # Балансовые колонки.
    for c in range(1, max_col + 1):
        key = (r1[c] + " " + r2[c]).lower()
        if "в кассе" in key and layout["cash_balance"] is None:
            layout["cash_balance"] = c
        elif "на карте" in key and layout["card_balance"] is None:
            layout["card_balance"] = c
        elif ("на рс" in key or "рс/терминал" in key) and layout["rs_balance"] is None:
            layout["rs_balance"] = c

    # Служебные колонки.
    for c in range(1, max_col + 1):
        key = (r1[c] + " " + r2[c]).lower()
        if "категори" in key and layout["category"] is None:
            layout["category"] = c
        if ("оформ" in key or "кредит" in key) and layout["credit"] is None:
            layout["credit"] = c
        if "поясн" in key and layout["desc"] is None:
            layout["desc"] = c

    def merged_span(root: int) -> tuple[int, int]:
        for rng in ws.merged_cells.ranges:
            if rng.min_row == 1 and rng.min_col <= root <= rng.max_col:
                return rng.min_col, rng.max_col
        return root, root + 2

    def money_group(label: str) -> dict[str, Optional[int]]:
        for root in range(1, max_col + 1):
            if r1[root].lower() == label:
                start, end = merged_span(root)
                cols: dict[str, Optional[int]] = {"cash": None, "rs": None, "card": None}
                for c in range(start, min(end, max_col) + 1):
                    sub = r2[c].lower()
                    if not sub:
                        continue
                    if "налич" in sub:
                        cols["cash"] = c
                    elif "карте" in sub or "карт" in sub:
                        cols["card"] = c
                    elif "рс" in sub:
                        cols["rs"] = c
                return cols
        return {"cash": None, "rs": None, "card": None}

    exp = money_group("расход")
    inc = money_group("приход")
    layout["exp_cash"], layout["exp_rs"], layout["exp_card"] = exp["cash"], exp["rs"], exp["card"]
    layout["inc_cash"], layout["inc_rs"], layout["inc_card"] = inc["cash"], inc["rs"], inc["card"]

    # Сотрудники (колонки ЗП) — идут сразу после колонки с пояснениями.
    after_desc = (layout["desc"] or 12) + 1
    stop = {"пояснения", "комментарий", "примечание", "note", "зп"}
    for c in range(after_desc, max_col + 1):
        label = (r2[c] or r1[c]).strip()
        if not label:
            break
        if label.lower() in stop:
            break
        if any(ch.isalpha() for ch in label):
            layout["employees"][label] = c

    data_cols = [v for k, v in layout.items() if isinstance(v, int) and v]
    if layout["employees"]:
        data_cols.extend(layout["employees"].values())
    layout["max_data_col"] = max(data_cols) if data_cols else 13
    return layout


def _column_name(layout: dict[str, Any], role: str, row: int) -> str:
    col = layout[role]
    if not col:
        return ""
    return f"{get_column_letter(col)}{row}"


def _balance_formula(layout: dict[str, Any], cur: int, prev: int, role: str) -> Optional[str]:
    """Балансовая формула для строки cur, ссылающаяся на предыдущую prev.

    cash:  =баланскассаprev - расход-наличныеcur + приход-наличныеcur
    card:  =баланскартаprev  - расход-по-картеcur       + приход-по-картеcur
    rs:    =балансРСprev     + приход-по-РСcur          - расход-по-РСcur
    """
    bal = layout[role + "_balance"]
    if role == "cash":
        sub, add = layout["exp_cash"], layout["inc_cash"]
    elif role == "card":
        sub, add = layout["exp_card"], layout["inc_card"]
    else:
        sub, add = layout["inc_rs"], layout["exp_rs"]
    if not bal or not sub or not add:
        return None
    L = get_column_letter
    if role == "rs":
        return f"={L(bal)}{prev}+{L(sub)}{cur}-{L(add)}{cur}"
    return f"={L(bal)}{prev}-{L(sub)}{cur}+{L(add)}{cur}"


# ---------------------------------------------------------------- book


@dataclass
class SaveResult:
    path: str
    backup: str
    synced_at: str
    rows: int = 0


class ExcelBook:
    """Работа с конкретным файлом-ведомостью с защитой и бэкапами."""

    def __init__(self, path: str | Path | None = None, backup_keep: int = 40) -> None:
        self.path = Path(path or default_path()).expanduser()
        self.backup_dir = self.path.parent / "backups"
        self.backup_keep = max(5, int(backup_keep))
        self._lock = threading.RLock()

    # ---------------------------------------------------------- helpers
    def ensure(self) -> Path:
        """Создаёт файл по шаблону, если его ещё нет."""
        if not self.path.exists():
            self._create_default()
        return self.path

    def _open(self):
        """Открывает файл (контекстный менеджер) с авто-закрытием."""
        from contextlib import contextmanager

        @contextmanager
        def _cm() -> Any:
            wb = load_workbook(self.path)
            try:
                yield wb
            finally:
                wb.close()

        return _cm()

    def sheets(self) -> list[str]:
        with self._open() as wb:
            return list(wb.sheetnames)

    def default_sheet(self) -> str:
        """Лист с самой поздней датой (текущий)."""
        with self._open() as wb:
            best, best_name = None, wb.sheetnames[0]
            for ws in wb.worksheets:
                for row in ws.iter_rows(min_col=1, max_col=1):
                    if isinstance(row[0].value, datetime):
                        if best is None or row[0].value > best:
                            best, best_name = row[0].value, ws.title
            return best_name

    def layout(self, sheet: str | None = None) -> dict[str, Any]:
        with self._open() as wb:
            ws = wb[sheet or self.default_sheet()]
            return detect_layout(ws)

    def employees(self, sheet: str | None = None) -> dict[str, int]:
        return self.layout(sheet)["employees"]

    def categories(self, sheet: str | None = None) -> list[str]:
        seen: list[str] = []
        for op in self.read(sheet):
            cat = (op.get("category") or "").strip()
            if cat and cat not in seen:
                seen.append(cat)
        return seen

    def _data_extent(self, ws: Any) -> int:
        """Последняя строка с данными (по дате в колонке A)."""
        last = DATA_START_ROW - 1
        for row in ws.iter_rows(min_row=DATA_START_ROW, min_col=1, max_col=1):
            if isinstance(row[0].value, (datetime, date)):
                last = row[0].row if row[0].row else last
                if row[0].row > last:
                    last = row[0].row
        return last

    # ---------------------------------------------------------- reading
    def read(self, sheet: str | None = None, use_cache: bool = True) -> list[dict[str, Any]]:
        """Читает операции из Excel; use_cache=True использует быстрый SQLite-кэш."""
        if use_cache:
            try:
                from cache_manager import get_cached_operations
                cache_path = self.path.parent / "data" / "cache.db"
                ops = get_cached_operations(self.path, cache_path, sheet or self.default_sheet())
                # Добавляем поля income/expenses для полной совместимости
                for op in ops:
                    op.setdefault("income", [])
                    op.setdefault("expenses", [])
                return ops
            except Exception:  # noqa: BLE001
                # Если кэш не сработал — читаем напрямую из Excel
                pass
        
        with self._open() as wb:
            ws = wb[sheet or self.default_sheet()]
            layout = detect_layout(ws)
            ops: list[dict[str, Any]] = []
            for row in ws.iter_rows(min_row=DATA_START_ROW):
                a = row[0].value
                if not isinstance(a, (datetime, date)):
                    continue
                r = row[0].row
                rec: dict[str, Any] = {
                    "row": r,
                    "date": a.date() if isinstance(a, datetime) else a,
                }
                methods: list[tuple[str, float]] = []
                for method, role in (("наличные", "inc_cash"), ("по РС", "inc_rs"), ("по карте СБ", "inc_card")):
                    col = layout[role]
                    if col and isinstance(ws.cell(r, col).value, (int, float)):
                        methods.append((method, float(ws.cell(r, col).value or 0)))
                rec["income"] = methods
                rec["income_total"] = round(sum(v for _, v in methods), 2)

                expenses: list[tuple[str, float]] = []
                for method, role in (("наличные", "exp_cash"), ("по РС", "exp_rs"), ("по карте СБ", "exp_card")):
                    col = layout[role]
                    if col and isinstance(ws.cell(r, col).value, (int, float)):
                        expenses.append((method, float(ws.cell(r, col).value or 0)))
                rec["expenses"] = expenses
                rec["expense_total"] = round(sum(v for _, v in expenses), 2)

                credit = ws.cell(r, layout["credit"]).value if layout["credit"] else None
                rec["credit"] = float(credit) if isinstance(credit, (int, float)) else 0.0
                rec["category"] = (ws.cell(r, layout["category"]).value or "") if layout["category"] else ""
                rec["desc"] = (ws.cell(r, layout["desc"]).value or "") if layout["desc"] else ""

                salaries: dict[str, float] = {}
                for name, col in layout["employees"].items():
                    v = ws.cell(r, col).value
                    if isinstance(v, (int, float)):
                        salaries[name] = float(v)
                rec["salaries"] = salaries
                rec["salary_total"] = round(sum(salaries.values()), 2)
                ops.append(rec)
            return ops

    # ---------------------------------------------------------- writing
    def is_file_open(self) -> bool:
        if not self.path.exists():
            return False
        try:
            for lock in self.path.parent.glob("~$*"):
                stem = self.path.stem.lower()
                if stem in lock.name.lower():
                    return True
        except OSError:
            pass
        try:
            with self.path.open("r+b"):
                pass
        except (PermissionError, OSError):
            return True
        return False

    def backup(self) -> str:
        if not self.path.exists():
            return ""
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        target = self.backup_dir / f"{self.path.stem}_{stamp}{self.path.suffix}"
        shutil.copy2(self.path, target)
        backups = sorted(self.backup_dir.glob(f"{self.path.stem}_*{self.path.suffix}"),
                         key=lambda p: p.stat().st_mtime, reverse=True)
        for old in backups[self.backup_keep:]:
            try:
                old.unlink()
            except OSError:
                pass
        return str(target)

    def _save(self, wb: Workbook) -> SaveResult:
        if self.is_file_open():
            raise ExcelFileLockedError(
                "Файл ведомости сейчас открыт в Excel. Закройте его и повторите."
            )
        temp = self.path.with_name(f".{self.path.stem}.{os.getpid()}.{threading.get_ident()}.tmp.xlsx")
        try:
            wb.save(temp)
            backup_path = self.backup()
            try:
                os.replace(temp, self.path)
                # Инвалидируем кэш после успешной записи
                self._invalidate_cache()
            except (PermissionError, OSError) as exc:
                raise ExcelFileLockedError(
                    "Файл ведомости заблокирован (возможно, открыт в Excel)."
                ) from exc
        finally:
            if temp.exists():
                try:
                    temp.unlink()
                except OSError:
                    pass
        return SaveResult(path=str(self.path), backup=backup_path or "",
                          synced_at=datetime.now().astimezone().isoformat(timespec="seconds"))

    def _invalidate_cache(self) -> None:
        """Инвалидирует кэш после записи/удаления."""
        try:
            cache_path = self.path.parent / "data" / "cache.db"
            if cache_path.exists():
                from cache_manager import CacheDB
                db = CacheDB(cache_path)
                db.set_metadata("excel_mtime", str(self.path.stat().st_mtime if self.path.exists() else 0))
        except Exception:  # noqa: BLE001
            pass

    def _sync_operation_to_cache(self, op: dict[str, Any], row: int, layout: dict[str, Any]) -> None:
        """Синхронизирует одну операцию в SQLite-кэш сразу после записи в Excel."""
        try:
            cache_path = self.path.parent / "data" / "cache.db"
            from cache_manager import CacheDB
            
            db = CacheDB(cache_path)
            
            # Считаем приход и расход из операции
            income_total = 0.0
            expense_total = 0.0
            payment = (op.get("payment") or "").strip().lower()
            
            amount = float(op.get("amount") or 0)
            if "расход" in payment:
                expense_total = amount
            else:
                income_total = amount
            
            # Считаем авансы (категории с "аванс" в названии)
            salaries = op.get("salaries") or {}
            salary_total = sum(salaries.values())
            
            # Определяем category и desc
            category = op.get("category") or ""
            desc = op.get("desc") or ""
            
            # Считаем кредит
            credit = float(op.get("credit") or 0)
            
            # Записываем операцию в кэш
            db.insert_operation({
                "row": row,
                "date": op.get("date"),
                "income_total": round(income_total, 2),
                "expense_total": round(expense_total, 2),
                "credit": round(credit, 2),
                "category": category,
                "desc": desc,
                "salaries": salaries,
                "salary_total": round(salary_total, 2),
            }, synced=True)
            
            # Обновляем mtime кэша, чтобы не было дубликатов при следующем обновлении
            excel_mtime = self.path.stat().st_mtime if self.path.exists() else 0.0
            db.set_metadata("excel_mtime", str(excel_mtime))
            
        except Exception:  # noqa: BLE001
            # Если синхронизация не удалась, не останавливаем операцию
            pass

    @staticmethod
    def _copy_style(src: Any, dst: Any) -> None:
        font = src.font
        color = None
        try:
            if font and font.color and getattr(font.color, "rgb", None):
                color = Color(rgb=str(font.color.rgb))
        except Exception:  # noqa: BLE001
            color = None
        dst.font = Font(name=font.name, size=font.size, bold=font.bold, color=color) if font else BODY_FONT
        align = src.alignment
        if align is not None:
            dst.alignment = Alignment(horizontal=align.horizontal, vertical=align.vertical,
                                      wrap_text=align.wrap_text)
        dst.number_format = src.number_format or "General"
        dst.border = BORDER

    def append(self, op: dict[str, Any], sheet: str | None = None) -> dict[str, Any]:
        """Дописывает операцию. op: date, category, desc, payment, amount,
        credit(bool/float), salaries {name: value}."""
        if self.is_file_open():
            raise ExcelFileLockedError(
                "Файл ведомости сейчас открыт в Excel. Закройте его и повторите."
            )
        with self._open() as wb:
            ws = wb[sheet or self.default_sheet()]
            layout = detect_layout(ws)
            cur = DATA_START_ROW
            while cur <= ws.max_row:
                if not isinstance(ws.cell(cur, layout["date"]).value, (datetime, date)):
                    break
                cur += 1

            when = op.get("date") or date.today()
            if isinstance(when, datetime):
                when = when.date()
            ws.cell(cur, layout["date"], when)
            prev = cur - 1

            amount = float(op.get("amount") or 0)
            payment = (op.get("payment") or "").strip().lower()
            credit_amount = float(op.get("credit") or 0)
            if credit_amount > 0 and layout["credit"]:
                ws.cell(cur, layout["credit"], credit_amount)
            if amount > 0:
                role = None
                if "расход" in payment:
                    channel = ("по карте сб" if "карт" in payment
                               else "по рс" if "рс" in payment or "термин" in payment
                               else "наличные")
                    role = {"наличные": "exp_cash", "по рс": "exp_rs", "по карте сб": "exp_card"}.get(channel)
                else:
                    role = {"наличные": "inc_cash", "по рс": "inc_rs", "по рс/терминал": "inc_rs",
                            "по карте сб": "inc_card", "карта": "inc_card", "терминал": "inc_rs"}.get(payment)
                if role and layout[role]:
                    ws.cell(cur, layout[role], amount)

            if op.get("category") and layout["category"]:
                ws.cell(cur, layout["category"], str(op["category"]))
            if op.get("desc") and layout["desc"]:
                ws.cell(cur, layout["desc"], str(op["desc"]))
            for name, value in (op.get("salaries") or {}).items():
                col = self._ensure_employee_column(ws, layout, name, sheet)
                if col and value:
                    ws.cell(cur, col, float(value))

            self._write_formulas(layout, ws, cur, prev)
            self._style_from(ws, layout, cur, max(prev, DATA_START_ROW))
            result = {"row": cur, **asdict(self._save(wb))}
            
            # Синхронизируем операцию в кэш сразу после записи в Excel
            self._sync_operation_to_cache(op, cur, layout)
            return result

    @staticmethod
    def _channel_role(payment: str) -> Optional[tuple[str, str]]:
        """Возвращает (тип: приход/расход, роль колонки) для метода оплаты.

        payment — нормолизованная строка. Примеры: 'наличные', 'по рс/терминал',
        'по карте сб', 'расход (наличные)'. Возвращает (роль прихода или расхода,
        роль канала) либо (None, None)."""
        payment = (payment or "").strip().lower()
        if "расход" in payment:
            channel = ("по карте сб" if "карт" in payment
                       else "по рс" if "рс" in payment or "термин" in payment
                       else "наличные")
            return "exp", {"наличные": "exp_cash", "по рс": "exp_rs", "по карте сб": "exp_card"}.get(channel)
        role = {"наличные": "inc_cash", "по рс": "inc_rs", "по рс/терминал": "inc_rs",
                "по карте сб": "inc_card", "карта": "inc_card", "терминал": "inc_rs"}.get(payment)
        return ("inc", role) if role else (None, None)

    def _ensure_employee_column(self, ws: Any, layout: dict[str, Any], name: str,
                                sheet: str | None = None) -> Optional[int]:
        """Обеспечивает колонку ЗП для сотрудника name; при отсутствии добавляет.

        Для сотрудников, которых ещё нет в колонках листа (новые мастера из
        справочника), создаётся новая колонка сразу после последней колонки ЗП.
        Хедер расширяется, чтобы detect_layout подхватил её при следующем чтении.
        """
        existing = layout.get("employees") or {}
        if name in existing:
            return existing[name]
        emp_cols = list(existing.values())
        if emp_cols:
            new_col = max(emp_cols) + 1
        else:
            new_col = (layout.get("desc") or 12) + 2  # первая колонка после пояснений
        ws.cell(1, new_col, name)
        existing[name] = new_col
        layout["employees"] = existing
        layout["max_data_col"] = max(layout.get("max_data_col", 1), new_col)
        return new_col

    def append_many(self, ops: list[dict[str, Any]], sheet: str | None = None) -> dict[str, Any]:
        """Записывает несколько строк одной операции (по одной позиции на строку).

        Каждая запись — оп dict с полями: date, payment, amount, credit, category,
        desc, salaries. Балансовые формулы считаются по-цепочке, бэкап — один.
        Возвращает словарь с номерами записанных строк.
        """
        ops = [o for o in ops or []]
        if not ops:
            raise ExcelSyncError("Нет позиций для записи")
        if self.is_file_open():
            raise ExcelFileLockedError(
                "Файл ведомости сейчас открыт в Excel. Закройте его и повторите."
            )
        with self._open() as wb:
            ws = wb[sheet or self.default_sheet()]
            layout = detect_layout(ws)
            cur = DATA_START_ROW
            while cur <= ws.max_row:
                if not isinstance(ws.cell(cur, layout["date"]).value, (datetime, date)):
                    break
                cur += 1
            start = cur
            rows_written: list[int] = []

            for op in ops:
                when = op.get("date") or date.today()
                if isinstance(when, datetime):
                    when = when.date()
                ws.cell(cur, layout["date"], when)

                amount = float(op.get("amount") or 0)
                payment = (op.get("payment") or "").strip().lower()
                group, role = self._channel_role(payment)
                if role and layout[role] and amount > 0:
                    ws.cell(cur, layout[role], amount)

                credit_amount = float(op.get("credit") or 0)
                if credit_amount > 0 and layout["credit"]:
                    ws.cell(cur, layout["credit"], credit_amount)

                if op.get("category") and layout["category"]:
                    ws.cell(cur, layout["category"], str(op["category"]))
                if op.get("desc") and layout["desc"]:
                    ws.cell(cur, layout["desc"], str(op["desc"]))
                for name, value in (op.get("salaries") or {}).items():
                    col = self._ensure_employee_column(ws, layout, name, sheet)
                    if col and value:
                        ws.cell(cur, col, float(value))

                self._write_formulas(layout, ws, cur, cur - 1)
                self._style_from(ws, layout, cur, max(cur - 1, DATA_START_ROW))
                rows_written.append(cur)
                cur += 1

            result = {**asdict(self._save(wb)), "first_row": start, "rows": rows_written}
            
            # Синхронизируем все записанные операции в кэш сразу
            for op, row_num in zip(ops, rows_written):
                self._sync_operation_to_cache(op, row_num, layout)
            return result

    def delete(self, row: int, sheet: str | None = None) -> dict[str, Any]:
        """Удаляет строку-операцию row и восстанавливает балансовые формулы."""
        if self.is_file_open():
            raise ExcelFileLockedError(
                "Файл ведомости сейчас открыт в Excel. Закройте его и повторите."
            )
        with self._open() as wb:
            ws = wb[sheet or self.default_sheet()]
            layout = detect_layout(ws)
            if row < DATA_START_ROW or row > ws.max_row:
                raise ExcelSyncError("Неверный номер строки для удаления")
            ws.delete_rows(row, 1)
            self._rewrite_formulas(ws, layout)
            return {"row": row, **asdict(self._save(wb))}

    def _write_formulas(self, layout: dict[str, Any], ws: Any, cur: int, prev: int) -> None:
        for role in ("cash", "card", "rs"):
            formula = _balance_formula(layout, cur, prev, role)
            col = layout[role + "_balance"]
            if formula and col:
                ws.cell(cur, col, formula)

    def _rewrite_formulas(self, ws: Any, layout: dict[str, Any]) -> None:
        """Пересчитывает балансовые формулы всех строк данных после удаления."""
        last = self._data_extent(ws)
        if last < DATA_START_ROW:
            return
        for row in range(DATA_START_ROW, last + 1):
            self._write_formulas(layout, ws, row, row - 1)

    def _style_from(self, ws: Any, layout: dict[str, Any], cur: int, prev: int) -> None:
        ws.cell(cur, layout["date"]).number_format = DATE_FORMAT
        for c in range(1, layout["max_data_col"] + 1):
            src = ws.cell(prev, c) if prev >= DATA_START_ROW and prev != cur else None
            dst = ws.cell(cur, c)
            if src is not None and (src.value is not None or dst.value is not None):
                self._copy_style(src, dst)
                dst.border = BORDER

    # ---------------------------------------------------------- default
    def _create_default(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        ws = wb.active
        ws.title = f"Касса {datetime.now().year}"
        ws.merge_cells("B1:B2"); ws["B1"] = "в кассе (наличные)"
        ws.merge_cells("C1:C2"); ws["C1"] = "на карте СБ"
        ws.merge_cells("D1:D2"); ws["D1"] = "на РС/терминал"
        ws.merge_cells("E1:G1"); ws["E1"] = "расход"
        ws.merge_cells("H1:K1"); ws["H1"] = "приход"
        ws.merge_cells("M1:M2"); ws["M1"] = "пояснения к поступлению или выдаче денег (кому/за что)"
        for cell, val in (("A1", " "), ("E2", "наличные"), ("F2", "по РС"), ("G2", "по карте СБ"),
                          ("H2", "наличные"), ("I2", "по РС/ терминал"), ("J2", "по карте СБ"),
                          ("K2", "оформ.  в кредит/рассрочку"), ("L2", "категория")):
            ws[cell] = val
        employees = ["Сергей Ф", "Леха", "Геннадий П", "Рома П", "Денис М", "Максим М", "Сергей Т", "Дима Ш"]
        ws.merge_cells(f"N1:{get_column_letter(12 + len(employees))}1")
        ws["N1"] = "ЗП"
        for i, name in enumerate(employees):
            ws.cell(2, 14 + i, name)
        for c in range(1, 15 + len(employees)):
            cell = ws.cell(1, c) or ws.cell(1, c)
            if c > 1 and ws.cell(1, c).value:
                ws.cell(1, c).fill = HDR_FILL
                ws.cell(1, c).font = HDR_FONT
        wb.save(self.path)
        wb.close()


__all__ = [
    "ExcelBook", "ExcelSyncError", "ExcelFileLockedError", "SaveResult",
    "default_path", "detect_layout", "DEFAULT_FILE",
]