"""Автотесты PROTECTOR: прайс, ЗП, Excel-синхронизация, AI и обновление."""
from __future__ import annotations

import json
import shutil
import sys
import tempfile
import unittest
import zipfile
from datetime import date
from pathlib import Path

PROJECT = Path(__file__).resolve().parents[1]
if str(PROJECT) not in sys.path:
    sys.path.insert(0, str(PROJECT))

from ai_consultant import AIConsultant, PriceBook, money, parse_radius, size_matches  # noqa: E402
from bot_worker import Notifier, format_booking_message  # noqa: E402
from config_manager import ConfigManager  # noqa: E402
from database import Database, salary_preview  # noqa: E402
from excel_sync import ExcelFileLockedError, ExcelSync  # noqa: E402
from updater import Updater  # noqa: E402


class BaseCase(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp(prefix="protector_test_"))
        self.db = Database(self.tmp / "protector.db")
        self.config = ConfigManager(self.tmp / "config.json")
        self.addCleanup(self._cleanup)

    def _cleanup(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)

    def price(self, category: str, size: str, variant: str | None = None) -> float:
        for item in self.db.list_price_items(category):
            if item["size"] == size and (variant is None or item["variant"] == variant):
                return float(item["price"])
        raise AssertionError(f"Нет цены {category} / {size} / {variant}")

    def make_operation(self, amount: float = 17000.0, stages: list | None = None) -> dict:
        return self.db.create_operation(
            date=date(2026, 12, 2),
            client="Сергей",
            car="Suzuki Vitara R19",
            order_description="Диски R19, австрийское серебро",
            amount=amount,
            payment_method="Терминал (карта)",
            comment="Предоплата 50%",
            stages=stages
            or [
                {
                    "work_type": "Покраска",
                    "master_id": self.db.list_masters()[0]["id"],
                    "master_name": self.db.list_masters()[0]["name"],
                    "stage_amount": 12000,
                    "salary_type": "percent",
                    "salary_rate": 40,
                },
                {
                    "work_type": "Алмазная проточка",
                    "master_id": self.db.list_masters()[1]["id"],
                    "master_name": self.db.list_masters()[1]["name"],
                    "stage_amount": 5000,
                    "salary_type": "percent",
                    "salary_rate": 35,
                },
            ],
        )


class PriceListTests(BaseCase):
    def test_seeded_rows_and_powder_prices(self) -> None:
        items = self.db.list_price_items()
        self.assertEqual(len(items), 88)
        self.assertEqual(self.price("Порошковая покраска", "R19", "Стандарт"), 17000.0)
        self.assertEqual(self.price("Порошковая покраска", "R19", "Оригинал"), 20500.0)
        self.assertEqual(self.price("Порошковая покраска", "R13–R14", "Стандарт"), 9000.0)
        self.assertEqual(self.price("Порошковая покраска", "R23", "Оригинал"), 28000.0)
        self.assertEqual(self.price("Порошковая покраска", "MOTO", "Стандарт"), 8000.0)

    def test_diamond_sandblast_and_geometry(self) -> None:
        self.assertEqual(self.price("Алмазная проточка", "R13", "Одноширокие"), 4000.0)
        self.assertEqual(self.price("Алмазная проточка", "R17", "Разноширокие"), 7500.0)
        self.assertEqual(self.price("Алмазная проточка", "R23", "Разноширокие"), 13500.0)
        self.assertEqual(self.price("Пескоструйная очистка", "R13–R14"), 2500.0)
        self.assertEqual(self.price("Пескоструйная очистка", "MOTO"), 2000.0)
        self.assertEqual(self.price("Правка геометрии", "R21"), 2500.0)
        self.assertEqual(self.price("Бережный шиномонтаж", "R18", "Легковые"), 3000.0)
        self.assertEqual(self.price("Бережный шиномонтаж", "R20–R22", "Кроссоверы"), 4400.0)

    def test_edit_price_reflected_in_ai_prompt(self) -> None:
        consultant = AIConsultant(self.db, self.config)
        item = next(
            row
            for row in self.db.list_price_items("Порошковая покраска")
            if row["size"] == "R19" and row["variant"] == "Оригинал"
        )
        self.db.update_price_item(item["id"], price=23400)
        prompt = consultant.system_prompt()
        self.assertIn("R19 — 23 400 ₽", prompt)
        self.assertEqual(self.price("Порошковая покраска", "R19", "Оригинал"), 23400.0)


class SalaryTests(BaseCase):
    def test_salary_rules(self) -> None:
        self.assertEqual(salary_preview("percent", 40, 10000), 4000.0)
        self.assertEqual(salary_preview("fixed", 1200, 10000), 1200.0)
        self.assertEqual(salary_preview("percent", 40, 10000, manual_amount=1500), 1500.0)
        self.assertEqual(salary_preview("percent", 40, 0), 0.0)

    def test_operation_calculates_salary_and_summary(self) -> None:
        operation = self.make_operation()
        self.assertEqual(len(operation["salaries"]), 2)
        self.assertEqual(operation["salaries"][0]["amount"], 4800.0)
        self.assertEqual(operation["salaries"][1]["amount"], 1750.0)
        self.assertTrue(operation["operation_id"].startswith("OP-20261202-"))

        summary = self.db.summary("2026-12-01", "2026-12-31")
        self.assertEqual(summary["income_total"], 17000.0)
        self.assertEqual(summary["salary_total"], 6550.0)
        self.assertEqual(summary["margin"], 10450.0)
        self.assertEqual(summary["operations"], 1)
        self.assertEqual(summary["by_payment"][0]["payment_method"], "Терминал (карта)")
        self.assertEqual(summary["by_master"][0]["total"], 4800.0)

    def test_manual_override_and_update(self) -> None:
        operation = self.make_operation()
        master = self.db.list_masters()[0]
        self.db.update_operation(
            operation["operation_id"],
            date=date(2026, 12, 3),
            client="Сергей П.",
            car="Suzuki",
            order_description="Покраска + ремонт скола",
            amount=20000,
            payment_method="Наличные",
            comment="",
            stages=[
                {
                    "work_type": "Покраска",
                    "master_id": master["id"],
                    "master_name": master["name"],
                    "stage_amount": 20000,
                    "salary_type": "percent",
                    "salary_rate": 40,
                    "manual_override": True,
                    "amount": 7000,
                }
            ],
        )
        updated = self.db.get_operation(operation["operation_id"])
        assert updated is not None
        self.assertEqual(updated["client"], "Сергей П.")
        self.assertEqual(updated["date"], "2026-12-03")
        self.assertEqual(updated["salaries"][0]["amount"], 7000.0)
        self.assertEqual(len(updated["salaries"]), 1)

    def test_delete_operation(self) -> None:
        operation = self.make_operation()
        self.assertTrue(self.db.delete_operation(operation["operation_id"]))
        self.assertIsNone(self.db.get_operation(operation["operation_id"]))
        self.assertEqual(self.db.summary("2026-12-01", "2026-12-31")["income_total"], 0.0)

    def test_requires_stages_and_client(self) -> None:
        with self.assertRaises(ValueError):
            self.db.create_operation(
                date=date(2026, 12, 2),
                client="",
                car="",
                order_description="",
                amount=100,
                payment_method="Наличные",
                stages=[],
            )
        with self.assertRaises(ValueError):
            self.make_operation(stages=[{"work_type": "Покраска", "master_name": ""}])


class ExcelSyncTests(BaseCase):
    def setUp(self) -> None:
        super().setUp()
        self.excel_path = self.tmp / "YandexDisk" / "PROTECTOR" / "protector_studio.xlsx"
        self.sync = ExcelSync(self.db, self.excel_path, backup_dir=self.tmp / "backups")

    def test_sync_creates_workbook_with_all_sheets(self) -> None:
        from openpyxl import load_workbook

        operation = self.make_operation()
        result = self.sync.sync_all()
        self.assertTrue(Path(result.path).exists())
        self.assertEqual(result.rows, 1)
        workbook = load_workbook(self.excel_path)
        self.assertEqual(
            workbook.sheetnames, ["Ведомость", "Приходы", "ЗП", "Сводка"]
        )
        ledger = workbook["Ведомость"]
        self.assertEqual(ledger["A5"].value, "Операция")
        self.assertEqual(ledger["C6"].value, "ПРИХОД")
        self.assertEqual(ledger["C7"].value, "ЗП")
        self.assertEqual(ledger["C8"].value, "ЗП")
        self.assertEqual(ledger["I6"].value, 17000)
        self.assertAlmostEqual(ledger["K7"].value, 4800)
        self.assertEqual(workbook["Приходы"]["C6"].value, "Сергей")
        self.assertEqual(workbook["ЗП"]["D6"].value, operation["salaries"][0]["master_name"])
        self.assertFalse(self.db.get_sync_state()["dirty"])
        workbook.close()

    def test_resync_is_idempotent_and_backups_created(self) -> None:
        from openpyxl import load_workbook

        self.make_operation(amount=10000)
        self.sync.sync_all()
        self.make_operation(amount=5000)
        self.sync.sync_all()
        workbook = load_workbook(self.excel_path)
        incomes = [
            row for row in workbook["Ведомость"].iter_rows(min_row=6, values_only=True)
            if row[2] == "ПРИХОД"
        ]
        self.assertEqual(len(incomes), 2)
        self.assertEqual(len(list((self.tmp / "backups").glob("*.xlsx"))), 1)
        workbook.close()

    def test_locked_file_is_not_overwritten(self) -> None:
        self.make_operation()
        self.sync.sync_all()
        before = self.excel_path.read_bytes()
        lock = self.excel_path.parent / f"~${self.excel_path.name}"
        lock.write_text("locked", encoding="utf-8")
        self.assertTrue(self.sync.is_file_open())
        with self.assertRaises(ExcelFileLockedError):
            self.sync.sync_all()
        self.assertEqual(self.excel_path.read_bytes(), before)
        self.assertTrue(self.db.get_sync_state()["dirty"])
        lock.unlink()
        self.sync.sync_all()
        self.assertFalse(self.db.get_sync_state()["dirty"])

    def test_delete_and_edit_are_reflected_after_resync(self) -> None:
        from openpyxl import load_workbook

        operation = self.make_operation()
        self.sync.sync_all()
        master = self.db.list_masters()[0]
        self.db.update_operation(
            operation["operation_id"],
            date=date(2026, 12, 2),
            client="Сергей",
            car="Suzuki",
            order_description="Покраска",
            amount=99000,
            payment_method="Наличные",
            stages=[
                {
                    "work_type": "Покраска",
                    "master_id": master["id"],
                    "master_name": master["name"],
                    "stage_amount": 99000,
                    "salary_type": "percent",
                    "salary_rate": 40,
                }
            ],
        )
        self.sync.sync_all()
        workbook = load_workbook(self.excel_path)
        self.assertEqual(workbook["Приходы"]["F6"].value, 99000)
        workbook.close()
        self.db.delete_operation(operation["operation_id"])
        self.sync.sync_all()
        workbook = load_workbook(self.excel_path)
        self.assertEqual(workbook["Приходы"].max_row, 5)
        workbook.close()


class ConsultantTests(BaseCase):
    def test_radius_and_size_helpers(self) -> None:
        self.assertEqual(parse_radius("R19"), 19)
        self.assertEqual(parse_radius("диски r 17"), 17)
        self.assertIsNone(parse_radius("без радиуса"))
        self.assertTrue(size_matches("R13–R14", 13))
        self.assertTrue(size_matches("R13–R14", 14))
        self.assertFalse(size_matches("R13–R14", 15))
        self.assertTrue(size_matches("R20–R22", 21))
        self.assertFalse(size_matches("MOTO", 17))

    def test_demo_answer_uses_database_prices(self) -> None:
        consultant = AIConsultant(self.db, self.config)
        self.assertFalse(consultant.is_live)
        reply = consultant.answer([], "Сколько стоит покраска R19 в оригинал?")
        self.assertEqual(reply.mode, "demo")
        self.assertIn("17 000 ₽", reply.text)
        self.assertIn("20 500 ₽", reply.text)
        self.assertIn("R19", reply.text)

    def test_demo_booking_is_parsed(self) -> None:
        consultant = AIConsultant(self.db, self.config)
        reply = consultant.answer([], "Меня зовут Сергей, +7 927 123-45-67, хочу покрасить R19")
        self.assertIsNotNone(reply.booking)
        assert reply.booking is not None
        self.assertEqual(reply.booking["name"], "Сергей")
        self.assertIn("927", reply.booking["phone"])
        self.assertEqual(reply.booking["radius"], "R19")
        self.assertEqual(reply.booking["service"], "Порошковая покраска")

    def test_demo_handles_tire_question(self) -> None:
        consultant = AIConsultant(self.db, self.config)
        reply = consultant.answer([], "Нужен шиномонтаж на кроссовер R18")
        self.assertIn("3 200 ₽", reply.text)
        self.assertIn("шиномонтаж", reply.text.lower())

    def test_price_book_compacts(self) -> None:
        book = PriceBook(self.db)
        text = book.compact_prompt()
        self.assertIn("Порошковая покраска", text)
        self.assertIn("R23", text)
        self.assertEqual(book.price_for_work_type("Вулкан"), "300 ₽")
        self.assertEqual(money(20500), "20 500 ₽")


class ConfigTests(BaseCase):
    def test_defaults_and_persistence(self) -> None:
        self.assertEqual(self.config.get("ai.providers.aitunnel.base_url"), "https://api.aitunnel.ru/v1")
        self.assertEqual(self.config.get("ai.providers.neurozal.base_url"), "https://api.neurozal.ru/v1")
        self.config.set("ai.providers.aitunnel.api_key", "sk-test")
        self.config.set("excel_path", "D:/Disk/protector.xlsx")
        self.config.save()
        raw = json.loads((self.tmp / "config.json").read_text(encoding="utf-8"))
        self.assertEqual(raw["ai"]["providers"]["aitunnel"]["api_key"], "sk-test")
        reloaded = ConfigManager(self.tmp / "config.json")
        self.assertEqual(reloaded.get("ai.providers.aitunnel.api_key"), "sk-test")
        self.assertEqual(reloaded.get("excel_path"), "D:/Disk/protector.xlsx")
        self.assertTrue(reloaded.excel_path == Path("D:/Disk/protector.xlsx"))

    def test_corrupted_config_falls_back_to_defaults(self) -> None:
        (self.tmp / "config.json").write_text("{ broken json", encoding="utf-8")
        config = ConfigManager(self.tmp / "config.json")
        self.assertEqual(config.get("studio.name"), "PROTECTOR")
        self.assertEqual(config.get("ai.active_provider"), "aitunnel")

    def test_provider_switch(self) -> None:
        self.config.set("ai.active_provider", "neurozal")
        provider = self.config.provider()
        self.assertEqual(provider["name"], "neurozal")
        self.assertEqual(provider["model"], "DeepSeek-V4.1-Flash-1017")


class NotifierTests(BaseCase):
    def test_booking_message_and_disabled_telegram(self) -> None:
        text = format_booking_message(
            {"name": "Сергей", "phone": "+7 927 000-11-22", "service": "Покраска", "radius": "R19"}
        )
        self.assertIn("Сергей", text)
        self.assertIn("R19", text)
        notifier = Notifier(self.db, self.config)
        ok, error = notifier.send_telegram("тест")
        self.assertFalse(ok)
        self.assertIn("токен", error.lower())

    def test_booking_saved_locally(self) -> None:
        booking_id = self.db.add_booking(
            session_id="test",
            name="Сергей",
            phone="+7 927 000-11-22",
            radius="R19",
            service="Порошковая покраска",
        )
        bookings = self.db.list_bookings()
        self.assertEqual(bookings[0]["id"], booking_id)
        self.assertEqual(bookings[0]["notified"], 0)


class UpdaterTests(BaseCase):
    def test_version_compare(self) -> None:
        updater = Updater(self.config)
        info = updater.check({"version": "1.1.0", "url": "https://example.com/a.zip"})
        self.assertTrue(info.available)
        self.assertEqual(info.current, "1.0.0")
        same = updater.check({"version": "1.0.0"})
        self.assertFalse(same.available)
        older = updater.check({"version": "0.9.9"})
        self.assertFalse(older.available)

    def test_apply_keeps_user_data(self) -> None:
        project = self.tmp / "project"
        project.mkdir()
        (project / "app.py").write_text("# old version", encoding="utf-8")
        (project / "config.json").write_text('{"keep": true}', encoding="utf-8")
        (project / "protector.db").write_bytes(b"sqlite")

        archive = self.tmp / "update.zip"
        with zipfile.ZipFile(archive, "w") as bundle:
            for name in ("app.py", "database.py", "excel_sync.py", "ai_consultant.py"):
                bundle.writestr(name, f"# new {name}")
            bundle.writestr("config.json", '{"overwrite": true}')
            bundle.writestr("protector.db", b"evil")
            bundle.writestr(".venv/evil.py", "# should be skipped")

        updater = Updater(self.config, project_dir=project)
        result = updater.apply(archive)
        self.assertTrue(result["restart_required"])
        self.assertEqual((project / "app.py").read_text(encoding="utf-8"), "# new app.py")
        self.assertEqual(
            (project / "config.json").read_text(encoding="utf-8"), '{"keep": true}'
        )
        self.assertEqual((project / "protector.db").read_bytes(), b"sqlite")
        self.assertFalse((project / ".venv" / "evil.py").exists())
        backups = list((project / "backups").glob("update_*/app.py"))
        self.assertEqual(len(backups), 1)
        self.assertEqual(backups[0].read_text(encoding="utf-8"), "# old version")

    def test_rejects_unsafe_archive(self) -> None:
        archive = self.tmp / "evil.zip"
        with zipfile.ZipFile(archive, "w") as bundle:
            bundle.writestr("../escape.py", "# bad")
            bundle.writestr("app.py", "# ok")
        updater = Updater(self.config, project_dir=self.tmp / "project2")
        with self.assertRaises(ValueError):
            updater._validate_archive(archive)


if __name__ == "__main__":
    unittest.main(verbosity=2)
