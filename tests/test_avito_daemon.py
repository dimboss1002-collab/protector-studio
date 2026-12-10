"""Focused offline checks: no browser launch, API requests, or production database."""
from __future__ import annotations

import json
import logging
import shutil
import subprocess
import sys
import tempfile
import unittest
from contextlib import ExitStack
from pathlib import Path
from unittest.mock import MagicMock, Mock, patch

PROJECT = Path(__file__).resolve().parents[1]
if str(PROJECT) not in sys.path:
    sys.path.insert(0, str(PROJECT))

# Importing the daemon must not open its production log in this test process.
with patch.object(logging, "basicConfig"), patch("logging.handlers.RotatingFileHandler"):
    import avito_daemon as avito
from pid_lock import acquire_pid_lock


def message(text="", direction=None, attrs=None, parent_attrs=None, attachment=None):
    node = Mock()
    attributes = dict(attrs or {})
    if direction:
        attributes["data-direction"] = direction
    node.get_attribute.side_effect = attributes.get
    node.inner_text.return_value = text
    node.evaluate.return_value = attachment
    node.locator.return_value.first.get_attribute.side_effect = (parent_attrs or {}).get
    return node


def page_with(*messages):
    page = Mock()
    page.url = "https://www.avito.ru/profile/messenger"
    page.locator.return_value.all.return_value = list(messages)
    return page


class PidLockTests(unittest.TestCase):
    def test_cross_process_contention_metadata_and_stale_file(self):
        with tempfile.TemporaryDirectory(prefix="avito_lock_") as directory:
            path = Path(directory) / "daemon.pid"
            path.write_text('{"pid":99999999}', encoding="utf-8")
            probe = (
                "from pid_lock import acquire_pid_lock; import sys; "
                "lock = acquire_pid_lock(sys.argv[1]); "
                "print('acquired' if lock else 'busy'); "
                "lock.close() if lock else None"
            )
            first = acquire_pid_lock(path)
            self.assertIsNotNone(first)
            with first:
                # Windows denies reads over the locked byte; metadata is checked
                # after release, while subprocess contention checks actual ownership.
                result = subprocess.run(
                    [sys.executable, "-c", probe, str(path)], cwd=PROJECT,
                    capture_output=True, text=True, check=True,
                )
                self.assertEqual(result.stdout.strip(), "busy")
            self.assertEqual(json.loads(path.read_text())["pid"], __import__("os").getpid())
            result = subprocess.run(
                [sys.executable, "-c", probe, str(path)], cwd=PROJECT,
                capture_output=True, text=True, check=True,
            )
            self.assertEqual(result.stdout.strip(), "acquired")
            self.assertTrue(path.exists())

    def test_process_exit_releases_lock_without_deleting_pid_file(self):
        with tempfile.TemporaryDirectory(prefix="avito_lock_exit_") as directory:
            path = Path(directory) / "daemon.pid"
            script = (
                "from pid_lock import acquire_pid_lock; import os,sys; "
                "lock = acquire_pid_lock(sys.argv[1]); os._exit(0 if lock else 1)"
            )
            subprocess.run([sys.executable, "-c", script, str(path)], cwd=PROJECT, check=True)
            self.assertTrue(path.exists())
            lock = acquire_pid_lock(path)
            self.assertIsNotNone(lock)
            lock.close()

    def test_second_bot_returns_without_launch_and_releases_on_failure(self):
        with patch.object(avito, "acquire_pid_lock", return_value=None), patch.object(avito, "_run_bot") as run:
            avito.run_bot()
            run.assert_not_called()
        handle = MagicMock()
        with patch.object(avito, "acquire_pid_lock", return_value=handle), patch.object(
            avito, "_run_bot", side_effect=RuntimeError("stop")
        ):
            with self.assertRaises(RuntimeError):
                avito.run_bot(headless=True)
            handle.__exit__.assert_called_once()


class HistoryTests(unittest.TestCase):
    def test_stale_chat_over_two_hours_is_skipped(self):
        now = __import__("datetime").datetime(2026, 12, 10, 17, 0)
        self.assertTrue(avito._chat_is_stale("Иван\nПокраска дисков\n14:00", now=now))
        self.assertFalse(avito._chat_is_stale("Иван\nПокраска дисков\n16:00", now=now))
        # Clock drift: timestamp slightly ahead of system time is fresh, not stale
        self.assertFalse(avito._chat_is_stale("Иван\nПокраска дисков\n17:05", now=now))
        for date_label in ("сегодня", "вчера", "пн", "вс", "10.12", "10.12.2026"):
            with self.subTest(date_label=date_label):
                self.assertTrue(avito._chat_is_stale(f"Иван\nПокраска дисков\n{date_label}", now=now))

    def test_manager_phone_reply_is_recognized(self):
        self.assertRegex("Вы: Позвоните 8 (8352) 59-07-99", avito._PHONE_RE)
        self.assertRegex("+7 927 000-11-22", avito._PHONE_RE)

    def test_explicit_direction_only_and_system_priority(self):
        cases = [
            (message(attrs={"class": "message-count-container"}), None),
            (message(direction="incoming"), "user"),
            (message(parent_attrs={"class": "styles-messageIncoming-abc"}), "user"),
            (message(parent_attrs={"data-direction": "outgoing"}), "assistant"),
            (message(attrs={"class": "messageOwn-abc"}), "assistant"),
            (message(direction="incoming", attrs={"class": "system-message"}), None),
            (message(direction="outgoing"), "assistant"),
        ]
        for node, expected in cases:
            with self.subTest(expected=expected):
                self.assertEqual(avito._message_role(node), expected)

    def test_unknown_system_or_empty_latest_never_reveals_older_incoming(self):
        for latest in (message("unknown"), message("event", attrs={"class": "system"}), message(direction="incoming")):
            self.assertEqual(avito.read_chat_history(page_with(message("old", "incoming"), latest)), [])

    def test_photo_history_keeps_caption_and_earlier_photos(self):
        history = avito.read_chat_history(page_with(
            message("", "incoming", attachment="photo"),
            message("Здравствуйте", "outgoing"),
            message("Сколько стоит ремонт?", "incoming", attachment="photo"),
        ))
        self.assertEqual([item["role"] for item in history], ["user", "assistant", "user"])
        self.assertEqual(history[0]["content"], avito._PHOTO_ANNOTATION)
        self.assertIn("Сколько стоит ремонт?", history[-1]["content"])
        self.assertIn(avito._PHOTO_ANNOTATION, history[-1]["content"])


@unittest.skipUnless(shutil.which("node"), "Node is required for the mocked DOM detector test")
class AttachmentDOMTests(unittest.TestCase):
    def test_real_detector_against_mock_dom(self):
        node = Mock()
        avito._message_attachment_kind(node)
        detector = node.evaluate.call_args.args[0]
        harness = r'''
const detect = eval('(' + JSON.parse(process.argv[1]) + ')');
class Element {
    constructor(attrs = {}, width = 0, height = 0, natural = 0, visible = true) {
        this.attrs = attrs; this.width = width; this.height = height;
        this.naturalWidth = natural; this.naturalHeight = natural;
        this.src = attrs.src || ''; this.currentSrc = this.src;
        this.children = []; this.parentElement = null; this.visible = visible;
    }
    add(child) { child.parentElement = this; this.children.push(child); return this; }
    getAttribute(key) { return this.attrs[key] || null; }
    getClientRects() { return this.visible ? [{}] : []; }
    getBoundingClientRect() { return {width: this.width, height: this.height}; }
    matches(selector) {
        return selector.split(',').some(part => {
            if (part.trim() === 'img') return this.attrs.tag === 'img';
            const match = part.trim().match(/^\[([^=]+)="([^"]+)"\]$/);
            return match && this.attrs[match[1]] === match[2];
        });
    }
    querySelectorAll(selector) {
        return this.children.flatMap(child => [
            ...(child.matches(selector) ? [child] : []), ...child.querySelectorAll(selector)
        ]);
    }
}
const root = child => new Element().add(child);
const img = (attrs={}, w=200, h=200, n=600) => new Element({tag:'img', ...attrs},w,h,n);
const cases = [
    [root(img({class:'avatar'})), null],
    [root(new Element({class:'user-avatar'}).add(img())), null],
    [root(img({alt:'emoji'})), null],
    [root(img({src:'https://cdn/avatars/large.png'})), null],
    [root(img({src:'https://cdn/emoji/smile.png'})), null],
    [root(img({class:'toolbar-icon'})), null],
    [root(img({},24,24,600)), null],
    [root(img({},200,200,32)), null],
    [root(img({src:'https://site/image.svg'})), null],
    [root(img({},500,96,600)), null],
    [root(img()), 'photo'],
    [root(new Element({'data-marker':'message/image'},0,0,0)), 'photo'],
    [root(new Element({'data-marker':'message/image', class:'emoji'})), null],
    [root(new Element({'data-marker':'message/file'})), 'file'],
    [root(new Element({'data-marker':'profile/image'})), null],
    [root(new Element({'data-marker':'message/image'},100,100,600,false)), null]
];
console.log(JSON.stringify(cases.map(([node, expected]) => [detect(node), expected])));
'''
        result = subprocess.run(
            ["node", "-e", harness, json.dumps(detector)], capture_output=True, text=True, check=True,
        )
        for actual, expected in json.loads(result.stdout):
            self.assertEqual(actual, expected)


class MessageFlowTests(unittest.TestCase):
    def setUp(self):
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        self.patches = {}
        values = {
            "load_processed": {}, "_load_handover_chats": {}, "load_config": {"test": True},
            "_check_login_loss": False, "_is_delivery_or_foreign_listing": False,
            "_chat_has_our_listing": (True, "Покраска дисков"),
            "ask_brain": "Ремонт оценит мастер, подскажите диаметр диска.",
            "_record_avito_alert": None, "_pause_for_handover": None, "save_processed": None,
        }
        for name, value in values.items():
            self.patches[name] = self.stack.enter_context(patch.object(avito, name, return_value=value))
        self.sleep = self.stack.enter_context(patch.object(avito.time, "sleep"))
        self.row = Mock()
        self.row.inner_text.return_value = "Иван\nПокраска дисков\nСколько стоит?"
        self.row.get_attribute.return_value = "/profile/messenger/channel/123"
        self.stack.enter_context(patch.object(avito, "find_chat_links", return_value=[self.row]))

    def test_text_photo_reaches_brain_and_alert_without_handover(self):
        page = page_with(message("Сколько стоит ремонт?", "incoming", attachment="photo"))
        avito.check_messages(page, {})
        history = self.patches["ask_brain"].call_args.args[0]
        self.assertIn(avito._PHOTO_ANNOTATION, history[-1]["content"])
        self.assertIn("Сколько стоит ремонт?", history[-1]["content"])
        self.patches["_record_avito_alert"].assert_called_once()
        self.patches["_pause_for_handover"].assert_not_called()
        page.locator.return_value.first.press.assert_called_once_with("Enter")

    def test_photo_only_hands_over_without_brain(self):
        page = page_with(message("", "incoming", attachment="photo"))
        avito.check_messages(page, {})
        self.patches["ask_brain"].assert_not_called()
        self.patches["_pause_for_handover"].assert_called_once()
        page.locator.return_value.first.press.assert_called_once_with("Enter")

    def test_unknown_latest_skips_brain_and_send(self):
        page = page_with(message("Ремонт?", "incoming"), message("unknown"))
        avito.check_messages(page, {})
        self.patches["ask_brain"].assert_not_called()
        page.locator.return_value.first.press.assert_not_called()

    def test_stale_chat_is_skipped_before_opening(self):
        from datetime import datetime, timedelta

        old_time = (datetime.now() - timedelta(hours=3)).strftime("%H:%M")
        self.row.inner_text.return_value = f"Иван\nПокраска дисков\n{old_time}\nСколько стоит?"
        page = page_with(message("Сколько стоит?", "incoming"))
        avito.check_messages(page, {})
        self.row.click.assert_not_called()
        self.patches["ask_brain"].assert_not_called()

    def test_phone_from_manager_preview_hands_over_and_pauses_chat(self):
        self.row.inner_text.return_value = "Иван\nПокраска дисков\nВы: Позвоните 8 (8352) 59-07-99"
        self.row.click = Mock()
        page = page_with(message("Позвоните 8 (8352) 59-07-99", "outgoing"))
        avito.check_messages(page, {})
        self.row.click.assert_not_called()
        self.patches["_pause_for_handover"].assert_called_once()
        self.patches["ask_brain"].assert_not_called()

    def test_already_handed_over_phone_preview_is_ignored(self):
        self.row.inner_text.return_value = "Иван\nПокраска дисков\nВы: Позвоните 8 (8352) 59-07-99"
        self.patches["_load_handover_chats"].return_value = {"href:/profile/messenger/channel/123": {}}
        avito.check_messages(page_with(message("Позвоните 8 (8352) 59-07-99", "outgoing")), {})
        self.patches["_pause_for_handover"].assert_not_called()
        self.patches["ask_brain"].assert_not_called()

    def test_message_flow_waits_for_consecutive_fragments(self):
        page = page_with(message("Покраска дисков", "incoming"))
        avito.check_messages(page, {})
        self.sleep.assert_any_call(4)

    def test_existing_support_foreign_own_and_delivery_filters(self):
        for card, delivery in (
            ("Поддержка Авито\nПокраска дисков\nЗдравствуйте", False),
            ("Иван\nПродажа дивана\nЗдравствуйте", False),
            ("Иван\nПокраска дисков\nВы: Здравствуйте", False),
            ("Иван\nПокраска дисков\nЗдравствуйте", True),
        ):
            self.row.inner_text.return_value = card
            self.patches["_is_delivery_or_foreign_listing"].return_value = delivery
            page = page_with(message("Здравствуйте", "incoming"))
            avito.check_messages(page, {})
            self.patches["ask_brain"].assert_not_called()
            page.locator.return_value.first.press.assert_not_called()


class AuthenticationAndAlertTests(unittest.TestCase):
    def test_login_detection_does_not_use_generic_login_text(self):
        page = Mock(url="https://www.avito.ru/login")
        self.assertTrue(avito._login_required(page))
        page.evaluate.assert_not_called()
        page.url = "https://www.avito.ru/profile/messenger"
        page.evaluate.return_value = False
        page.content.return_value = "Как войти в чат?"
        self.assertFalse(avito._login_required(page))
        page.content.assert_not_called()

    def test_alert_once_per_outage_and_retry_after_recovery(self):
        with patch.object(avito, "_auth_alert_active", False), patch.object(
            avito, "_login_required", side_effect=[True, True, False, True]
        ), patch.object(avito, "_record_avito_alert") as record:
            self.assertTrue(avito._check_login_loss(Mock()))
            self.assertTrue(avito._check_login_loss(Mock()))
            self.assertFalse(avito._check_login_loss(Mock()))
            self.assertTrue(avito._check_login_loss(Mock()))
            self.assertEqual(record.call_count, 2)
            self.assertTrue(record.call_args.kwargs["deduplicate"])

    def test_failed_alert_write_is_retried_on_next_poll(self):
        with patch.object(avito, "_auth_alert_active", False), patch.object(
            avito, "_login_required", return_value=True
        ), patch.object(avito, "_record_avito_alert", side_effect=[False, True]) as record:
            self.assertTrue(avito._check_login_loss(Mock()))
            self.assertFalse(avito._auth_alert_active)
            self.assertTrue(avito._check_login_loss(Mock()))
            self.assertTrue(avito._auth_alert_active)
            self.assertEqual(record.call_count, 2)

    def test_login_loss_stops_poll_before_reading_or_sending(self):
        with patch.object(avito, "load_processed", return_value={}), patch.object(
            avito, "_check_login_loss", return_value=True
        ), patch.object(avito.time, "sleep"), patch.object(avito, "find_chat_links") as links:
            page = page_with()
            avito.check_messages(page, {})
            links.assert_not_called()
            page.locator.assert_not_called()

    def test_sql_alert_deduplicates_unread_with_mock_connection(self):
        conn = MagicMock()
        conn.execute.return_value.__iter__ = Mock(return_value=iter([
            (0, name) for name in ("client_name", "message_preview", "chat_url", "is_read", "chat_key")
        ]))
        conn.execute.return_value.fetchone.return_value = (1,)
        connection = Mock()
        connection.__enter__ = Mock(return_value=conn)
        connection.__exit__ = Mock(return_value=False)
        with patch.object(avito.sqlite3, "connect", return_value=connection), patch.object(avito, "KASSA_DB"):
            avito._record_avito_alert(avito._AUTH_ALERT_KEY, "login", "required", deduplicate=True)
        self.assertFalse(any(call.args[0].startswith("INSERT") for call in conn.execute.call_args_list))

    def test_chat_urls(self):
        expected = "https://www.avito.ru/profile/messenger/channel/123"
        for key in ("href:/profile/messenger/channel/123", "href:" + expected, "123", "https://avito.ru/profile/messenger/channel/123"):
            self.assertEqual(avito._chat_url(key), expected)
        self.assertEqual(avito._chat_url(avito._AUTH_ALERT_KEY), "https://www.avito.ru/profile/messenger")
        self.assertEqual(avito._chat_url("https://example.com/bad"), "https://www.avito.ru/profile/messenger")


if __name__ == "__main__":
    unittest.main()
