"""Безопасная синхронизация SQLite → Excel на Яндекс Диске.

Главные правила:
* никогда не писать поверх файла, открытого в Excel;
* перед каждой записью делать резервную копию;
* сохранять во временный файл и подменять им основной атомарно;
* полностью пересобирать ведомость из базы, чтобыExcel не расходился с кассой.
"""
from __future__ import annotations

import os
import shutil
import tempfile
import threading
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from database import Database

COPPER = "C9A66B"
COPPER_DARK = "8A6A36"
INK = "12161C"
SLATE = "20262F"
LIGHT = "F5F2EC"
STRIPE = "FBF8F2"
WHITE = "FFFFFF"
GREEN = "2E7D5B"
RED = "B84A4A"

CURRENCY_FORMAT = '#,##0" ₽"'
THIN = Side(style="thin", color="D9D2C3")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


class ExcelSyncError(RuntimeError):
    pass


class ExcelFileLockedError(ExcelSyncError):
    pass


@dataclass
class SyncResult:
    path: str
    rows: int
    backup: str
    synced_at: str


def money_text(value: float) -> str:
    return f"{value:,.0f}".replace(",", " ")


class ExcelSync:
    def __init__(
        self,
        db: Database,
        path: str | Path,
        backup_dir: str | Path | None = None,
        backup_keep: int = 40,
    ) -> None:
        self.db = db
        self.path = Path(path).expanduser()
        self.backup_dir = Path(backup_dir) if backup_dir else self.path.parent / "backups"
        self.backup_keep = max(5, int(backup_keep))
        self._lock = threading.RLock()

    # --------------------------------------------------------------- lock
    def is_file_open(self) -> bool:
        """Проверяет Excel-лок и реальную возможность открыть файл на запись."""
        if not self.path.exists():
            return False
        parent = self.path.parent
        stem = self.path.stem.lower()
        try:
            for lock_file in parent.glob("~$*"):
                lock_name = lock_file.name.lower()
                if stem in lock_name or (len(stem) > 2 and stem[2:] in lock_name):
                    return True
        except OSError:
            pass
        try:
            with self.path.open("r+b"):
                pass
        except PermissionError:
            return True
        except OSError:
            return True
        # На Windows Excel часто не даёт переименовать открытую книгу.
        try:
            os.rename(self.path, self.path)
        except PermissionError:
            return True
        except OSError:
            pass
        return False

    # ------------------------------------------------------------- backup
    def backup(self) -> str:
        if not self.path.exists():
            return ""
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        target = self.backup_dir / f"{self.path.stem}_{stamp}{self.path.suffix}"
        shutil.copy2(self.path, target)
        backups = sorted(
            self.backup_dir.glob(f"{self.path.stem}_*{self.path.suffix}"),
            key=lambda item: item.stat().st_mtime,
            reverse=True,
        )
        for old in backups[self.backup_keep :]:
            try:
                old.unlink()
            except OSError:
                pass
        return str(target)

    # ------------------------------------------------------------- public
    def sync_all(self) -> SyncResult:
        with self._lock:
            if self.is_file_open():
                message = (
                    "Excel-файл сейчас открыт. Закройте его в Microsoft Excel "
                    "и повторите синхронизацию — данные кассы уже сохранены в SQLite."
                )
                self.db.set_sync_state(dirty=True, last_error=message, workbook_path=str(self.path))
                raise ExcelFileLockedError(message)
            self.path.parent.mkdir(parents=True, exist_ok=True)
            operations = self.db.list_operations(limit=100000)
            operations.reverse()
            workbook = self._build_workbook(operations)
            temp_path = self.path.with_name(
                f".{self.path.stem}.{os.getpid()}.{threading.get_ident()}.tmp.xlsx"
            )
            try:
                workbook.save(temp_path)
                # Контрольная проверка: файл должен открываться и содержать листы.
                check = load_workbook(temp_path, read_only=True)
                try:
                    if not {"Ведомость", "Приходы", "ЗП", "Сводка"}.issubset(check.sheetnames):
                        raise ExcelSyncError("Не удалось собрать обязательные листы Excel")
                finally:
                    check.close()
                backup_path = self.backup()
                try:
                    os.replace(temp_path, self.path)
                except PermissionError as exc:
                    raise ExcelFileLockedError(
                        "Excel-файл заблокирован. Закройте его и повторите синхронизацию."
                    ) from exc
            finally:
                if temp_path.exists():
                    try:
                        temp_path.unlink()
                    except OSError:
                        pass
            stamp = datetime.now().astimezone().isoformat(timespec="seconds")
            self.db.set_sync_state(
                dirty=False,
                last_sync_at=stamp,
                last_error="",
                workbook_path=str(self.path),
            )
            return SyncResult(
                path=str(self.path),
                rows=len(operations),
                backup=backup_path,
                synced_at=stamp,
            )

    def read_bytes(self) -> bytes | None:
        if not self.path.exists():
            return None
        return self.path.read_bytes()

    # ---------------------------------------------------------- workbook
    def _build_workbook(self, operations: list[dict[str, Any]]) -> Workbook:
        wb = Workbook()
        ws = wb.active
        ws.title = "Ведомость"
        self._sheet_ledger(ws, operations)
        self._sheet_income(wb.create_sheet("Приходы"), operations)
        self._sheet_salary(wb.create_sheet("ЗП"), operations)
        self._sheet_summary(wb.create_sheet("Сводка"), operations)
        wb.properties.creator = "PROTECTOR Studio"
        wb.properties.title = "Ведомость приходов и ЗП"
        wb.properties.subject = "Студия реставрации дисков и бережного шиномонтажа"
        return wb

    @staticmethod
    def _title_block(ws: Worksheet, title: str, subtitle: str, last_col: int) -> None:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
        cell = ws.cell(1, 1, "PROTECTOR")
        cell.font = Font(name="Arial", size=22, bold=True, color=COPPER)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 34
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
        cell = ws.cell(2, 1, subtitle)
        cell.font = Font(name="Arial", size=9, color="6B6458")
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=last_col)
        cell = ws.cell(3, 1, title)
        cell.font = Font(name="Arial", size=14, bold=True, color=INK)
        ws.row_dimensions[3].height = 24

    @staticmethod
    def _header(ws: Worksheet, row: int, headers: list[str]) -> None:
        for column, value in enumerate(headers, start=1):
            cell = ws.cell(row, column, value)
            cell.fill = PatternFill("solid", fgColor=INK)
            cell.font = Font(name="Arial", size=9, bold=True, color=WHITE)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER
        ws.row_dimensions[row].height = 32

    @staticmethod
    def _style_row(ws: Worksheet, row: int, columns: int, fill: str | None = None) -> None:
        for column in range(1, columns + 1):
            cell = ws.cell(row, column)
            cell.border = BORDER
            cell.font = Font(name="Arial", size=9, color=INK)
            cell.alignment = Alignment(vertical="top", wrap_text=column in (4, 5, 6, 7, 13))
            if fill:
                cell.fill = PatternFill("solid", fgColor=fill)

    @staticmethod
    def _money_cell(ws: Worksheet, row: int, column: int) -> None:
        cell = ws.cell(row, column)
        cell.number_format = CURRENCY_FORMAT
        cell.alignment = Alignment(horizontal="right", vertical="top")

    def _sheet_ledger(self, ws: Worksheet, operations: list[dict[str, Any]]) -> None:
        headers = [
            "Операция",
            "Дата",
            "Тип",
            "Клиент",
            "Автомобиль",
            "Заказ",
            "Вид работы",
            "Мастер",
            "Приход, ₽",
            "Оплата",
            "ЗП, ₽",
            "Ставка",
            "Примечание",
        ]
        last_col = len(headers)
        self._title_block(
            ws,
            "Ведомость приходов и начислений ЗП",
            "Чебоксары · Мясокомбинатский проезд, 14к1 · 8 (8352) 59-07-99 · гарантия 2 года",
            last_col,
        )
        ws["A4"] = f"Сформировано: {datetime.now().strftime('%d.%m.%Y %H:%M')}"
        ws["A4"].font = Font(name="Arial", size=8, italic=True, color="8B857A")
        self._header(ws, 5, headers)
        row = 6
        total_income = 0.0
        total_salary = 0.0
        for index, operation in enumerate(operations):
            stages = operation.get("salaries") or []
            op_fill = STRIPE if index % 2 else None
            income_values = [
                operation["operation_id"],
                date.fromisoformat(operation["date"]),
                "ПРИХОД",
                operation["client"],
                operation["car"],
                operation["order_description"],
                "",
                "",
                float(operation["amount"]),
                operation["payment_method"],
                None,
                "",
                operation.get("comment") or "",
            ]
            for column, value in enumerate(income_values, start=1):
                ws.cell(row, column, value)
            self._style_row(ws, row, last_col, op_fill)
            ws.cell(row, 2).number_format = "DD.MM.YYYY"
            ws.cell(row, 2).alignment = Alignment(horizontal="center", vertical="top")
            ws.cell(row, 3).font = Font(name="Arial", size=9, bold=True, color=GREEN)
            self._money_cell(ws, row, 9)
            total_income += float(operation["amount"])
            row += 1

            for stage in stages:
                salary_values = [
                    "",
                    date.fromisoformat(operation["date"]),
                    "ЗП",
                    operation["client"],
                    operation["car"],
                    operation["order_description"],
                    stage.get("work_type", ""),
                    stage.get("master_name", ""),
                    None,
                    "",
                    float(stage.get("amount", 0)),
                    self._rate_text(stage),
                    stage.get("note") or "",
                ]
                for column, value in enumerate(salary_values, start=1):
                    ws.cell(row, column, value)
                self._style_row(ws, row, last_col, op_fill)
                ws.cell(row, 2).number_format = "DD.MM.YYYY"
                ws.cell(row, 2).alignment = Alignment(horizontal="center", vertical="top")
                ws.cell(row, 3).font = Font(name="Arial", size=9, bold=True, color=COPPER_DARK)
                self._money_cell(ws, row, 11)
                total_salary += float(stage.get("amount", 0))
                row += 1
        if row == 6:
            ws.cell(row, 1, "Пока нет операций. Добавьте первый приход во вкладке «Касса».")
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
            ws.cell(row, 1).font = Font(name="Arial", size=10, italic=True, color="7A7468")
            ws.cell(row, 1).alignment = Alignment(horizontal="center")
            row += 1
        else:
            ws.cell(row, 1, "ИТОГО")
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
            ws.cell(row, 1).font = Font(name="Arial", size=10, bold=True, color=WHITE)
            ws.cell(row, 1).fill = PatternFill("solid", fgColor=SLATE)
            ws.cell(row, 1).alignment = Alignment(horizontal="right")
            ws.cell(row, 9, "=SUM(I6:I{})".format(row - 1))
            ws.cell(row, 11, "=SUM(K6:K{})".format(row - 1))
            for column in range(1, last_col + 1):
                ws.cell(row, column).fill = PatternFill("solid", fgColor=SLATE)
                ws.cell(row, column).border = BORDER
            for column in (9, 11):
                cell = ws.cell(row, column)
                cell.font = Font(name="Arial", size=10, bold=True, color=COPPER)
                cell.number_format = CURRENCY_FORMAT
                cell.alignment = Alignment(horizontal="right")
            row += 1
        widths = [17, 11, 9, 18, 18, 32, 18, 20, 14, 18, 14, 17, 28]
        for column, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(column)].width = width
        ws.freeze_panes = "A6"
        if row > 6:
            ws.auto_filter.ref = f"A5:M{max(5, row - 2)}"
        ws.print_title_rows = "1:5"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    @staticmethod
    def _rate_text(stage: dict[str, Any]) -> str:
        if not stage:
            return ""
        if stage.get("salary_type") == "fixed":
            return f"фикс {money_text(float(stage.get('salary_rate', 0)))} ₽"
        return f"{float(stage.get('salary_rate', 0)):g}%"

    def _sheet_income(self, ws: Worksheet, operations: list[dict[str, Any]]) -> None:
        headers = [
            "Дата",
            "Операция",
            "Клиент",
            "Автомобиль",
            "Заказ",
            "Сумма, ₽",
            "Способ оплаты",
            "Комментарий",
        ]
        self._title_block(
            ws,
            "Приходы денег",
            "Каждая строка — один приход от клиента",
            len(headers),
        )
        self._header(ws, 5, headers)
        row = 6
        for index, operation in enumerate(operations):
            values = [
                date.fromisoformat(operation["date"]),
                operation["operation_id"],
                operation["client"],
                operation["car"],
                operation["order_description"],
                float(operation["amount"]),
                operation["payment_method"],
                operation.get("comment", ""),
            ]
            for column, value in enumerate(values, start=1):
                ws.cell(row, column, value)
            self._style_row(ws, row, len(headers), STRIPE if index % 2 else None)
            ws.cell(row, 1).number_format = "DD.MM.YYYY"
            self._money_cell(ws, row, 6)
            row += 1
        widths = [11, 18, 20, 20, 38, 15, 20, 30]
        for column, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(column)].width = width
        ws.freeze_panes = "A6"
        if row > 6:
            ws.auto_filter.ref = f"A5:H{row - 1}"

    def _sheet_salary(self, ws: Worksheet, operations: list[dict[str, Any]]) -> None:
        headers = [
            "Дата",
            "Операция",
            "Вид работы",
            "Мастер",
            "База этапа, ₽",
            "Тип ставки",
            "Ставка",
            "ЗП, ₽",
            "Примечание",
        ]
        self._title_block(
            ws,
            "Начисления ЗП мастерам",
            "ЗП рассчитывается по проценту от этапа или фиксированной ставке",
            len(headers),
        )
        self._header(ws, 5, headers)
        row = 6
        for operation in operations:
            for stage in operation.get("salaries") or []:
                values = [
                    date.fromisoformat(operation["date"]),
                    operation["operation_id"],
                    stage["work_type"],
                    stage["master_name"],
                    float(stage["stage_amount"]),
                    "Процент" if stage["salary_type"] == "percent" else "Фикс",
                    (
                        f"{float(stage['salary_rate']):g}%"
                        if stage["salary_type"] == "percent"
                        else float(stage["salary_rate"])
                    ),
                    float(stage["amount"]),
                    stage.get("note", ""),
                ]
                for column, value in enumerate(values, start=1):
                    ws.cell(row, column, value)
                self._style_row(ws, row, len(headers), STRIPE if row % 2 == 0 else None)
                ws.cell(row, 1).number_format = "DD.MM.YYYY"
                self._money_cell(ws, row, 5)
                self._money_cell(ws, row, 8)
                if stage["salary_type"] == "percent":
                    ws.cell(row, 7).alignment = Alignment(horizontal="right")
                else:
                    ws.cell(row, 7).number_format = CURRENCY_FORMAT
                row += 1
        widths = [11, 18, 20, 22, 16, 12, 12, 14, 28]
        for column, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(column)].width = width
        ws.freeze_panes = "A6"
        if row > 6:
            ws.auto_filter.ref = f"A5:I{row - 1}"

    def _sheet_summary(self, ws: Worksheet, operations: list[dict[str, Any]]) -> None:
        last_col = 5
        self._title_block(
            ws,
            "Сводка по ведомости",
            "Итоги за всё время. Детализация по периодам — во вкладке «Журнал».",
            last_col,
        )
        all_time = self._aggregate(operations)
        row = 5
        ws.cell(row, 1, "По способам оплаты").font = Font(
            name="Arial", size=11, bold=True, color=COPPER_DARK
        )
        row += 1
        self._header(ws, row, ["Способ оплаты", "Сумма, ₽", "Количество", "", ""])
        row += 1
        for item in all_time["by_payment"]:
            ws.cell(row, 1, item["payment_method"])
            ws.cell(row, 2, float(item["total"]))
            ws.cell(row, 3, int(item["operations"]))
            self._style_row(ws, row, 3)
            self._money_cell(ws, row, 2)
            row += 1
        if not all_time["by_payment"]:
            ws.cell(row, 1, "Нет данных")
            row += 1
        row += 1
        ws.cell(row, 1, "Начисления ЗП мастерам").font = Font(
            name="Arial", size=11, bold=True, color=COPPER_DARK
        )
        row += 1
        self._header(ws, row, ["Мастер", "ЗП, ₽", "Начислений", "", ""])
        row += 1
        for item in all_time["by_master"]:
            ws.cell(row, 1, item["master_name"])
            ws.cell(row, 2, float(item["total"]))
            ws.cell(row, 3, int(item["entries"]))
            self._style_row(ws, row, 3)
            self._money_cell(ws, row, 2)
            row += 1
        if not all_time["by_master"]:
            ws.cell(row, 1, "Нет данных")
            row += 1
        row += 2
        ws.cell(row, 1, "Итог ведомости").font = Font(
            name="Arial", size=11, bold=True, color=COPPER_DARK
        )
        row += 1
        labels = [
            ("Приходы, ₽", all_time["income_total"]),
            ("ЗП, ₽", all_time["salary_total"]),
            ("Маржа, ₽", all_time["margin"]),
        ]
        for label, value in labels:
            ws.cell(row, 1, label).font = Font(name="Arial", size=10, bold=True)
            cell = ws.cell(row, 2, value)
            cell.number_format = CURRENCY_FORMAT
            cell.font = Font(name="Arial", size=11, bold=True, color=INK)
            ws.cell(row, 1).border = BORDER
            cell.border = BORDER
            row += 1
        widths = [34, 18, 16, 5, 5]
        for column, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(column)].width = width

    @staticmethod
    def _aggregate(operations: list[dict[str, Any]]) -> dict[str, Any]:
        by_payment: dict[str, dict[str, Any]] = {}
        by_master: dict[str, dict[str, Any]] = {}
        income_total = 0.0
        salary_total = 0.0
        for operation in operations:
            amount = float(operation["amount"])
            income_total += amount
            payment = operation["payment_method"]
            entry = by_payment.setdefault(
                payment, {"payment_method": payment, "total": 0.0, "operations": 0}
            )
            entry["total"] += amount
            entry["operations"] += 1
            for stage in operation.get("salaries") or []:
                salary = float(stage["amount"])
                salary_total += salary
                master = stage["master_name"]
                master_entry = by_master.setdefault(
                    master, {"master_name": master, "total": 0.0, "entries": 0}
                )
                master_entry["total"] += salary
                master_entry["entries"] += 1
        return {
            "by_payment": sorted(
                by_payment.values(), key=lambda item: item["total"], reverse=True
            ),
            "by_master": sorted(
                by_master.values(), key=lambda item: item["total"], reverse=True
            ),
            "income_total": round(income_total, 2),
            "salary_total": round(salary_total, 2),
            "margin": round(income_total - salary_total, 2),
        }
