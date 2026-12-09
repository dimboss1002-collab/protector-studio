"""Accounting regressions using isolated SQLite files and no Excel worker."""
from __future__ import annotations

import importlib.util
import json
import sqlite3
import sys
import tempfile
import threading
import unittest
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from datetime import date
from pathlib import Path
from unittest.mock import patch

PROJECT = Path(__file__).resolve().parents[1]
APP_SOURCE = PROJECT / "kassa_desktop" / "app.py"


class KassaAccountingTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="kassa_accounting_")
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)
        self.database = self.directory / "test.db"
        self.app = self.import_isolated_app()

    def import_isolated_app(self, database=None):
        """Redirect import-time initdb BEFORE executing app.py, suppress its worker."""
        database = database or self.database
        original_connect = sqlite3.connect
        connections = []

        def isolated_connect(_requested_database, *args, **kwargs):
            connections.append(database)
            return original_connect(database, *args, **kwargs)

        name = f"_kassa_accounting_{id(self)}_{len(sys.modules)}"
        spec = importlib.util.spec_from_file_location(name, APP_SOURCE)
        module = importlib.util.module_from_spec(spec)
        sys.modules[name] = module
        self.addCleanup(sys.modules.pop, name, None)
        original_path = list(sys.path)
        try:
            with patch.object(sqlite3, "connect", side_effect=isolated_connect), patch.object(
                threading.Thread, "start"
            ) as start:
                spec.loader.exec_module(module)
                self.assertTrue(connections, "Import must initialize only the temporary database")
                start.assert_called_once()
        finally:
            sys.path[:] = original_path
        # Subsequent endpoint calls keep using the same temporary DB after the
        # import-time global sqlite patch has been removed (including in threads).
        module.DB = database
        module.CFG = self.directory / "config.json"
        return module

    def rows(self, table):
        with self.app.dbconn() as connection:
            return [dict(row) for row in connection.execute(f"SELECT * FROM {table} ORDER BY id")]

    def queue(self):
        return [json.loads(row["payload"]) for row in self.rows("sync_queue")]

    def order(self, *, services=None, status="Готово, ожидает выдачи и оплаты"):
        return self.app.OrderIn(
            date="2026-11-23", client="Тестовый клиент", radius="R18", wheels=4,
            status=status, payment="Наличные" if status == "Оплачено сразу" else None,
            services=services if services is not None else [
                {"name": "Покраска", "amount": 12000, "master": "Первый", "master2": "Второй", "salary": 3000},
                {"name": "Правка", "amount": 4000, "master": "Первый", "salary": 1000},
            ],
        )

    def expense(self, *, amount=100, master=None, operation_date="2026-11-19"):
        return self.app.ExpenseIn(
            category="Расходники", comment="Тест", amount=amount,
            master=master, date=operation_date, payment="Наличные",
        )

    def assert_http(self, status, function, *args):
        with self.assertRaises(self.app.HTTPException) as raised:
            function(*args)
        self.assertEqual(raised.exception.status_code, status)

    def test_unpaid_two_master_order_accrues_split_salary_without_excel_queue(self):
        result = self.app.create_order(self.order())
        self.assertEqual(result["total"], 16000)
        stored = self.rows("orders")[0]
        self.assertEqual(stored["status"], "Готово, ожидает выдачи и оплаты")
        self.assertIsNone(stored["paid_date"])
        self.assertIsNone(stored["payment"])
        services = self.rows("services")
        self.assertEqual((services[0]["master"], services[0]["salary"]), ("Первый", 1500))
        self.assertEqual((services[0]["master2"], services[0]["salary2"]), ("Второй", 1500))
        self.assertEqual(sum(row["salary"] + row["salary2"] for row in services), 4000)
        self.assertEqual([row["excel_salary_exported"] for row in services], [0, 0])
        self.assertEqual(self.queue(), [])

    def test_discounted_payment_exports_proportional_income_and_salary_once(self):
        oid = self.app.create_order(self.order())["id"]
        self.app.pay_order(oid, self.app.PayIn(payment="Карта СБ", amount=12000))
        stored = self.rows("orders")[0]
        self.assertEqual(stored["total"], 12000)
        self.assertEqual(stored["paid_date"], date.today().isoformat())
        self.assertEqual(stored["status"], "Оплачено сразу")
        payloads = self.queue()
        self.assertEqual([item["amount"] for item in payloads], [9000, 3000])
        self.assertEqual(sum(item["amount"] for item in payloads), 12000)
        self.assertEqual(payloads[0]["salaries"], {"Первый": 1500, "Второй": 1500})
        self.assertEqual(payloads[1]["salaries"], {"Первый": 1000})
        self.assertTrue(all(item["payment"] == "по карте сб" for item in payloads))
        self.assertEqual([row["excel_salary_exported"] for row in self.rows("services")], [1, 1])
        self.assert_http(409, self.app.pay_order, oid, self.app.PayIn(payment="Наличные", amount=1))
        self.assertEqual(self.queue(), payloads)
        self.assertEqual(self.rows("orders")[0]["total"], 12000)
        self.assertEqual(len(self.rows("services")), 2)

    def test_legacy_export_flag_prevents_duplicate_salary_on_payment(self):
        oid = self.app.create_order(self.order())["id"]
        with self.app.dbconn() as connection:
            connection.execute("UPDATE services SET excel_salary_exported=1 WHERE order_id=?", (oid,))
        self.app.pay_order(oid, self.app.PayIn(payment="По РС", amount=15000))
        self.assertEqual(sum(item["amount"] for item in self.queue()), 15000)
        self.assertEqual([item["salaries"] for item in self.queue()], [{}, {}])
        self.assertEqual(sum(row["salary"] + row["salary2"] for row in self.rows("services")), 4000)

    def test_legacy_services_migrate_as_salary_already_exported(self):
        with self.app.dbconn() as connection:
            connection.executescript("""
                DROP TABLE services;
                CREATE TABLE services (
                    id INTEGER PRIMARY KEY, order_id INTEGER, name TEXT,
                    amount REAL, master TEXT, salary REAL
                );
                INSERT INTO orders(id,date,client,radius,wheels,status,total)
                VALUES(42,'2026-11-01','Старый заказ','R18',4,'Готово, ожидает выдачи и оплаты',4000);
                INSERT INTO services VALUES(1,42,'Правка',4000,'Первый',1400);
            """)
        self.app.initdb()
        self.app.initdb()
        migrated = self.rows("services")[0]
        self.assertEqual(migrated["excel_salary_exported"], 1)
        self.assertEqual(migrated["master2"], "")
        self.assertEqual(migrated["salary2"], 0)
        self.app.pay_order(42, self.app.PayIn(payment="Наличные"))
        self.assertEqual(len(self.queue()), 1)
        self.assertEqual(self.queue()[0]["amount"], 4000)
        self.assertEqual(self.queue()[0]["salaries"], {})
        self.assertEqual(self.rows("services")[0]["salary"], 1400)

    def test_paid_immediately_exports_two_master_salary_once(self):
        self.app.create_order(self.order(status="Оплачено сразу"))
        self.assertEqual(sum(item["amount"] for item in self.queue()), 16000)
        self.assertEqual(self.queue()[0]["salaries"], {"Первый": 1500, "Второй": 1500})
        self.assertEqual([row["excel_salary_exported"] for row in self.rows("services")], [1, 1])

    def test_worker_uses_desktop_excel_module_and_drains_one_payload(self):
        from kassa_desktop import excel_sync
        self.app.add_expense(self.expense(amount=725))
        book = unittest.mock.Mock()
        # Stop the infinite worker after its first successful append/queue update.
        with patch.object(excel_sync, 'ExcelBook', return_value=book) as factory, patch.object(self.app, 'backup_database'), patch.object(self.app.time, 'sleep', side_effect=KeyboardInterrupt):
            with self.assertRaises(KeyboardInterrupt):
                self.app.worker()
        factory.assert_called_once()
        book.append.assert_called_once()
        self.assertEqual(book.append.call_args.args[0]['amount'],725)
        self.assertEqual(self.rows('sync_queue')[0]['done'],1)

    def test_expense_honors_selected_date_in_database_and_excel_payload(self):
        self.app.add_expense(self.expense(operation_date="2026-10-02", amount=725.5))
        self.assertEqual(self.rows("expenses")[0]["date"], "2026-10-02")
        payload = self.queue()[0]
        self.assertEqual(payload["date"], "2026-10-02")
        self.assertEqual(payload["amount"], 725.5)
        self.assertEqual(payload["salaries"], {})
        self.assert_http(400, self.app.add_expense, self.expense(operation_date="2026-99-99"))
        self.assertEqual(len(self.rows("expenses")), 1)
        self.assertEqual(len(self.queue()), 1)

    def test_advance_deletion_cascades_only_to_its_linked_payout(self):
        # Same-day identical amounts must still use expense_id, not a broad match.
        for _ in range(2):
            self.app.payout(self.expense(amount=600, master="Первый"))
        expenses = self.rows("expenses")
        payouts = self.rows("payouts")
        self.assertEqual([row["expense_id"] for row in payouts], [row["id"] for row in expenses])
        self.assertEqual([row["date"] for row in payouts], ["2026-11-19"] * 2)
        self.app.delete_op("expense", expenses[0]["id"])
        self.assertEqual([row["id"] for row in self.rows("expenses")], [expenses[1]["id"]])
        self.assertEqual([row["id"] for row in self.rows("payouts")], [payouts[1]["id"]])
        self.assertEqual(self.rows("payouts")[0]["amount"], 600)

    def test_salary_overpayment_409_does_not_write_expense_payout_or_queue(self):
        self.app.create_order(self.order())
        self.app.payout(self.expense(amount=500, master="Первый"))
        before = {table: self.rows(table) for table in ("expenses", "payouts", "sync_queue")}
        # First master earned 2500, already received 500: available 2000.
        self.assert_http(409, self.app.close_payout, self.expense(amount=2000.01, master="Первый"))
        for table, expected in before.items():
            self.assertEqual(self.rows(table), expected)
        self.app.close_payout(self.expense(amount=2000, master="Первый"))
        self.assertEqual(sum(row["amount"] for row in self.rows("payouts")), 2500)
        self.assert_http(409, self.app.close_payout, self.expense(amount=1, master="Первый"))

    def test_concurrent_salary_close_only_one_request_passes(self):
        self.app.create_order(self.order())
        barrier = threading.Barrier(2)

        def close():
            barrier.wait(timeout=10)
            try:
                self.app.close_payout(self.expense(amount=2500, master="Первый"))
                return 200
            except self.app.HTTPException as exc:
                return exc.status_code

        with ThreadPoolExecutor(max_workers=2) as executor:
            futures = [executor.submit(close) for _ in range(2)]
            results = [future.result(timeout=20) for future in futures]
        self.assertCountEqual(results, [200, 409])
        self.assertEqual(len(self.rows("payouts")), 1)
        self.assertEqual(len(self.rows("expenses")), 1)
        self.assertEqual(self.rows("payouts")[0]["amount"], 2500)
        self.assertEqual(len(self.queue()), 1)

    def test_second_master_requires_first_master_before_any_writes(self):
        invalid = self.order(services=[
            {"name": "Правка", "amount": 4000, "master": "  ", "master2": "Второй", "salary": 1000}
        ])
        self.assert_http(400, self.app.create_order, invalid)
        for table in ("orders", "services", "sync_queue"):
            self.assertEqual(self.rows(table), [])

    def test_chat_key_migration_preserves_legacy_alert_and_accepts_new_key(self):
        legacy = self.directory / "legacy.db"
        with closing(sqlite3.connect(legacy)) as connection:
            connection.executescript("""
                CREATE TABLE avito_alerts (
                    id INTEGER PRIMARY KEY, created_at TEXT NOT NULL,
                    client_name TEXT DEFAULT '', message_preview TEXT DEFAULT '',
                    chat_url TEXT DEFAULT '', is_read INTEGER DEFAULT 0
                );
                INSERT INTO avito_alerts VALUES(7,'2026-11-01','Клиент','Фото','/chat',0);
            """)
        migrated = self.import_isolated_app(legacy)
        migrated.initdb()  # Migration is safe to repeat.
        with migrated.dbconn() as connection:
            columns = {row["name"] for row in connection.execute("PRAGMA table_info(avito_alerts)")}
            self.assertIn("chat_key", columns)
            old = dict(connection.execute("SELECT * FROM avito_alerts WHERE id=7").fetchone())
            self.assertEqual(old["client_name"], "Клиент")
            self.assertEqual(old["chat_key"], "")
            connection.execute(
                "INSERT INTO avito_alerts(created_at,client_name,chat_key) VALUES(?,?,?)",
                ("2026-11-02", "Новый", "href:/profile/messenger/channel/test"),
            )
        alerts = migrated.avito_alerts()
        self.assertEqual(len(alerts), 2)
        self.assertEqual(alerts[0]["chat_key"], "href:/profile/messenger/channel/test")


if __name__ == "__main__":
    unittest.main()
