"""Smoke-тест интерфейса: Streamlit AppTest прогоняет app.py как пользователь."""
from __future__ import annotations

import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

PROJECT = Path(__file__).resolve().parents[1]
if str(PROJECT) not in sys.path:
    sys.path.insert(0, str(PROJECT))

try:
    from streamlit.testing.v1 import AppTest

    HAS_APPTEST = True
except Exception:  # pragma: no cover - очень старый Streamlit
    HAS_APPTEST = False


@unittest.skipUnless(HAS_APPTEST, "streamlit.testing недоступен")
class AppSmokeTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp(prefix="protector_app_"))
        self.env_backup = {
            key: os.environ.get(key)
            for key in ("PROTECTOR_DB", "PROTECTOR_CONFIG", "PROTECTOR_EXCEL_PATH")
        }
        os.environ["PROTECTOR_DB"] = str(self.tmp / "protector.db")
        os.environ["PROTECTOR_CONFIG"] = str(self.tmp / "config.json")
        os.environ["PROTECTOR_EXCEL_PATH"] = str(self.tmp / "disk" / "protector.xlsx")
        self.addCleanup(self._cleanup)

    def _cleanup(self) -> None:
        for key, value in self.env_backup.items():
            if value is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = value
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _app(self) -> "AppTest":
        app = AppTest.from_file(str(PROJECT / "app.py"), default_timeout=90)
        app.run()
        return app

    def test_app_renders_all_tabs(self) -> None:
        app = self._app()
        self.assertEqual(len(app.exception), 0, msg=[str(e) for e in app.exception])
        self.assertTrue(any("PROTECTOR" in str(m.value) for m in app.markdown))
        labels = [tab.label for tab in app.tabs]
        self.assertEqual(len(labels), 9)  # 4 основных + 5 вложенных в «Справочники»
        self.assertIn("💬 AI-Консультант клиентов (Тест и Чаты)", labels[0])
        self.assertIn("💰 Касса: Приход и расчёт ЗП", labels[1])
        self.assertIn("📊 Журнал операций и ЗП мастеров", labels[2])
        self.assertIn("⚙️ Справочники, Прайс и Обновление", labels[3])
        for nested in ("💵 Прайс-лист", "👥 Мастера и ЗП", "🔑 Настройки и AI"):
            self.assertIn(nested, labels)

    def test_cash_form_creates_operation_and_excel(self) -> None:
        app = self._app()
        app.text_input(key="cash_client").set_value("Сергей")
        app.text_input(key="cash_car").set_value("Suzuki Vitara R19")
        app.text_input(key="cash_order").set_value("Диски R19, австрийское серебро")
        app.number_input(key="cash_amount").set_value(17000.0)
        app.number_input(key="cash_amount_0").set_value(17000.0)
        app.run()
        self.assertEqual(len(app.exception), 0, msg=[str(e) for e in app.exception])

        next(button for button in app.button if "Провести приход" in button.label).click()
        app.run()
        self.assertEqual(len(app.exception), 0, msg=[str(e) for e in app.exception])
        self.assertTrue((self.tmp / "protector.db").exists())
        self.assertTrue((self.tmp / "disk" / "protector.xlsx").exists())

        from database import Database

        db = Database(self.tmp / "protector.db")
        operations = db.list_operations()
        self.assertEqual(len(operations), 1)
        self.assertEqual(operations[0]["client"], "Сергей")
        self.assertEqual(operations[0]["amount"], 17000.0)
        self.assertTrue(operations[0]["salaries"])

    def test_chat_tab_answers_demo(self) -> None:
        app = self._app()
        self.assertEqual(len(app.exception), 0, msg=[str(e) for e in app.exception])
        chat = app.chat_input[0]
        chat.set_value("Сколько стоит покраска R19 в оригинал?")
        app.run()
        self.assertEqual(len(app.exception), 0, msg=[str(e) for e in app.exception])
        transcript = " ".join(str(item.value) for item in app.markdown)
        self.assertIn("17 000 ₽", transcript)
        self.assertIn("20 500 ₽", transcript)


if __name__ == "__main__":
    unittest.main(verbosity=2)
