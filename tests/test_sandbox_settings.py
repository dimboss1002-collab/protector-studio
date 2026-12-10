"""Offline regressions for sandbox errors and integration settings."""
from __future__ import annotations

import asyncio
import json
import unittest
from unittest.mock import patch

import requests
import bot_brain as brain
import tests.test_kassa_accounting as accounting

HISTORY = [{"role": "user", "content": "Сколько стоит покраска R17?"}]


def response(status, text):
    result = requests.Response()
    result.status_code = status
    result.encoding = "utf-8"
    result._content = text.encode("utf-8")
    result._content_consumed = True
    return result


def stream_response(*deltas):
    events = [json.dumps({"choices": [{"delta": delta}]}, ensure_ascii=False) for delta in deltas]
    return response(200, "".join("data: " + event + "\n\n" for event in events) + "data: [DONE]\n\n")


class SandboxSettingsTests(unittest.TestCase):
    def setUp(self):
        fixture = accounting.KassaAccountingTests()
        self.addCleanup(fixture.doCleanups)
        fixture.setUp()
        self.app = fixture.app
        self.directory = fixture.directory
        self.app.ROOT = self.directory
        self.enterContext(patch.object(brain, "CONFIG_FILE", self.app.CFG))
        self.enterContext(patch.object(brain, "get_pricelist", return_value="Тестовый прайс"))

    def request(self, method, path, payload=None):
        """Call the ASGI app directly; no sockets, httpx, or production worker."""
        async def call():
            sent = []
            body = json.dumps(payload).encode() if payload is not None else b""
            scope = {
                "type": "http", "asgi": {"version": "3.0"},
                "http_version": "1.1", "method": method, "scheme": "http",
                "path": path, "raw_path": path.encode(), "query_string": b"",
                "headers": [(b"content-type", b"application/json")],
                "client": ("127.0.0.1", 1), "server": ("test", 80),
            }

            async def receive():
                return {"type": "http.request", "body": body, "more_body": False}

            async def send(message):
                sent.append(message)

            await self.app.app(scope, receive, send)
            status = next(x["status"] for x in sent if x["type"] == "http.response.start")
            content = b"".join(x.get("body", b"") for x in sent if x["type"] == "http.response.body")
            return status, json.loads(content)

        return asyncio.run(call())

    def save_credentials(self, key_name="api_key", model_name="model", method="POST"):
        return self.request(method, "/api/settings", {key_name: "test-key", model_name: "test-model"})

    def test_save_read_and_request_all_credential_aliases(self):
        for method in ("POST", "PUT"):
            for key, model in (
                ("neurozal_api_key", "neurozal_model"),
                ("api_key", "model"),
                ("neuro_api_key", "neuro_model"),
            ):
                with self.subTest(method=method, key=key):
                    self.assertEqual(self.save_credentials(key, model, method), (200, {"ok": True}))
                    saved = self.app.cfg_read()
                    for alias in ("api_key", "neurozal_api_key", "neuro_api_key"):
                        self.assertEqual(saved[alias], "test-key")
                    for alias in ("model", "neurozal_model", "neuro_model"):
                        self.assertEqual(saved[alias], "test-model")
                    self.assertEqual(brain.get_llm_credentials({key: "test-key", model: "test-model"})[::2],
                                     ("test-key", "test-model"))
                    self.app.cfg_write({key: "test-key", model: "test-model"})
                    with patch.object(brain.requests, "post", return_value=stream_response(
                        {"content": "Покраска комплекта стоит 14500 рублей."}
                    )) as post:
                        status, data = self.request("POST", "/api/avito", {"messages": HISTORY})
                    self.assertEqual(status, 200)
                    self.assertIn("14500", data["reply"])
                    self.assertEqual(post.call_args.kwargs["headers"]["Authorization"], "Bearer test-key")
                    self.assertEqual(post.call_args.kwargs["json"]["model"], "test-model")
                    _, boot = self.request("GET", "/api/bootstrap")
                    self.assertEqual(boot["neurozal_model"], "test-model")

    def test_nested_credentials_remain_supported_and_synchronized(self):
        self.app.cfg_write({"ai": {"providers": {"neurozal": {
            "api_key": "nested-key", "model": "nested-model", "base_url": "https://example.test/v1/"
        }}}})
        self.assertEqual(brain.get_llm_credentials(),
                         ("nested-key", "https://example.test/v1", "nested-model"))
        self.save_credentials()
        nested = self.app.cfg_read()["ai"]["providers"]["neurozal"]
        self.assertEqual((nested["api_key"], nested["model"]), ("test-key", "test-model"))

    def test_new_aliases_take_precedence_and_blank_input_preserves_key(self):
        self.assertEqual(brain.get_llm_credentials({
            "neurozal_api_key": "new", "api_key": "old",
            "neurozal_model": "new-model", "model": "old-model",
        })[::2], ("new", "new-model"))
        self.save_credentials()
        self.request("PUT", "/api/settings", {"neurozal_api_key": "", "api_key": ""})
        self.assertEqual(self.app.cfg_read()["neurozal_api_key"], "test-key")

    def test_provider_http_status_and_full_body_survive_sandbox(self):
        self.save_credentials()
        for status in (400, 401, 403, 429, 500, 502, 503, 504):
            text = '  {"error": "Отказ NeuroZal: ' + ("подробности " * 60) + '"}\n'
            with self.subTest(status=status), patch.object(
                brain.requests, "post", return_value=response(status, text)
            ) as post:
                actual, data = self.request("POST", "/api/avito", {"messages": HISTORY})
                self.assertEqual(actual, status)
                self.assertEqual(data["detail"], text)
                post.assert_called_once()

    def test_local_timeout_is_504_and_does_not_retry(self):
        self.save_credentials()
        with patch.object(brain.requests, "post", side_effect=requests.exceptions.ReadTimeout("read timed out")) as post:
            status, data = self.request("POST", "/api/avito", {"messages": HISTORY})
            self.assertEqual(status, 504)
            self.assertIn("read timed out", data["detail"])
            self.assertIn("HTTP-ответ не получен", data["detail"])
            post.assert_called_once()

    def test_timeout_with_response_keeps_upstream_status_and_body(self):
        self.save_credentials()
        error = requests.exceptions.Timeout("timeout", response=response(524, "upstream timeout\n"))
        with patch.object(brain.requests, "post", side_effect=error):
            self.assertEqual(self.request("POST", "/api/avito", {"messages": HISTORY}),
                             (524, {"detail": "upstream timeout\n"}))

    def test_connection_failure_and_missing_key_are_actionable(self):
        with patch.object(brain.requests, "post") as post:
            status, data = self.request("POST", "/api/avito", {"messages": HISTORY})
            self.assertEqual(status, 400)
            self.assertIn("API-ключ", data["detail"])
            post.assert_not_called()
        self.save_credentials()
        with patch.object(brain.requests, "post", side_effect=requests.exceptions.ConnectionError("connection refused")):
            status, data = self.request("POST", "/api/avito", {"messages": HISTORY})
            self.assertEqual(status, 502)
            self.assertIn("connection refused", data["detail"])

    def test_daemon_keeps_empty_string_behavior_on_failure(self):
        self.save_credentials()
        with patch.object(brain.requests, "post", return_value=response(403, "denied")), patch.object(brain.time, "sleep"):
            self.assertEqual(brain.ask_brain(HISTORY), "")
        with patch.object(brain.requests, "post", side_effect=requests.exceptions.Timeout("timeout")) as post:
            self.assertEqual(brain.ask_brain(HISTORY), "")
            post.assert_called_once()

    def test_sse_joins_content_ignores_pings_and_stops_at_done(self):
        self.save_credentials()
        upstream = stream_response(
            {"role": "assistant"}, {"reasoning_content": "Внутренние рассуждения"},
            {"content": "Покраска комплекта "}, {"content": None},
            {"reasoning_content": "внутренние рассуждения"},
            {"content": "<think>Стоп, сейчас проверю. </think>стоит 14500 рублей."}, {},
        )
        body = upstream.text.replace("\n\n", "\n\n: PING\n\nevent: message\n")
        body += 'data: this must not be parsed after DONE\n'
        upstream = response(200, ': PING\n\n' + body)
        with patch.object(upstream, "close", wraps=upstream.close) as close, patch.object(
            upstream, "iter_lines", wraps=upstream.iter_lines
        ) as lines, patch.object(brain.requests, "post", return_value=upstream) as post:
            status, data = self.request("POST", "/api/avito", {"messages": HISTORY})
        self.assertEqual((status, data), (200, {"reply": "Покраска комплекта стоит 14500 рублей."}))
        lines.assert_called_once_with(decode_unicode=True)
        close.assert_called_once()
        kwargs = post.call_args.kwargs
        self.assertEqual(set(kwargs["json"]), {"model", "messages", "stream"})
        self.assertEqual(kwargs["json"]["model"], "test-model")
        self.assertEqual(kwargs["json"]["messages"][-1], HISTORY[-1])
        self.assertIs(kwargs["json"]["stream"], True)
        self.assertIs(kwargs["stream"], True)
        self.assertEqual(kwargs["timeout"], (15, 120))

    def test_empty_success_response_is_502_with_provider_body(self):
        self.save_credentials()
        body = 'data: {"choices": []}\n\ndata: [DONE]\n\n'
        with patch.object(brain.requests, "post", return_value=response(200, body)):
            status, data = self.request("POST", "/api/avito", {"messages": HISTORY})
        self.assertEqual(status, 502)
        self.assertIn('{"choices": []}', data["detail"])

    def test_unfinished_or_invalid_sse_never_returns_partial_reply(self):
        self.save_credentials()
        partial = 'data: {"choices": [{"delta": {"content": "Покраска стоит "}}]}\n\n'
        for ending in ("", "data: invalid-json\n\n"):
            with self.subTest(ending=ending), patch.object(
                brain.requests, "post", side_effect=lambda *a, **k: response(200, partial + ending)
            ), patch.object(brain.time, "sleep"):
                status, data = self.request("POST", "/api/avito", {"messages": HISTORY})
                self.assertEqual(status, 502)
                self.assertTrue(data["detail"])
                self.assertEqual(brain.ask_brain(HISTORY), "")

    def test_stream_disconnect_and_timeout_close_response_without_partial_reply(self):
        self.save_credentials()
        partial = 'data: {"choices": [{"delta": {"content": "Покраска стоит "}}]}'

        def interrupted(error):
            yield ": PING"
            yield partial
            raise error

        for error, expected_status in (
            (requests.exceptions.ChunkedEncodingError("stream disconnected"), 502),
            (requests.exceptions.ReadTimeout("read timed out"), 504),
            (requests.exceptions.ConnectionError(
                brain.ReadTimeoutError(None, "https://example.test", "read timed out")
            ), 504),
        ):
            with self.subTest(error=error):
                upstream = response(200, "")
                with patch.object(upstream, "iter_lines", side_effect=lambda **k: interrupted(error)), patch.object(
                    upstream, "close", wraps=upstream.close
                ) as close, patch.object(brain.requests, "post", return_value=upstream) as post:
                    status, data = self.request("POST", "/api/avito", {"messages": HISTORY})
                self.assertEqual(status, expected_status)
                self.assertIn(str(error), data["detail"])
                post.assert_called_once()
                close.assert_called_once()
                with patch.object(upstream, "iter_lines", side_effect=lambda **k: interrupted(error)), patch.object(
                    brain.requests, "post", return_value=upstream
                ), patch.object(brain.time, "sleep"):
                    self.assertEqual(brain.ask_brain(HISTORY), "")

    def test_telegram_ids_round_trip_both_files_preserving_other_settings(self):
        telegram = self.directory / "tg_bot" / "telegram_calc_config.json"
        telegram.parent.mkdir()
        telegram.write_text(json.dumps({"token": "test-token", "unrelated": True}), encoding="utf-8")
        status, _ = self.request("POST", "/api/settings", {
            "admin_ids": "123456789", "manager_ids": "987654321, 111222333,987654321",
        })
        self.assertEqual(status, 200)
        root = self.app.cfg_read()
        saved = json.loads(telegram.read_text(encoding="utf-8"))
        for config in (root, saved):
            self.assertEqual(config["admin_ids"], [123456789])
            self.assertEqual(config["manager_ids"], [987654321, 111222333])
        self.assertEqual(saved["token"], "test-token")
        self.assertTrue(saved["unrelated"])
        _, bootstrap = self.request("GET", "/api/bootstrap")
        self.assertEqual(bootstrap["admin_ids"], root["admin_ids"])
        self.assertEqual(bootstrap["manager_ids"], root["manager_ids"])
        self.request("PUT", "/api/settings", {"admin_ids": [], "manager_ids": []})
        for config in (self.app.cfg_read(), json.loads(telegram.read_text(encoding="utf-8"))):
            self.assertEqual(config["admin_ids"], [])
            self.assertEqual(config["manager_ids"], [])

    def test_invalid_telegram_ids_do_not_write_configs(self):
        self.app.cfg_write({"admin_ids": [123]})
        self.assertEqual(self.request("POST", "/api/settings", {"manager_ids": "not-a-number"})[0], 400)
        self.assertEqual(self.app.cfg_read(), {"admin_ids": [123]})
        self.assertFalse((self.directory / "tg_bot" / "telegram_calc_config.json").exists())


if __name__ == "__main__":
    unittest.main()
