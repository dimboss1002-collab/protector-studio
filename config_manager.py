"""Настройки студии PROTECTOR: загрузка, сохранение и безопасные пути.

Файл конфигурации лежит рядом с приложением. Ключи API никогда не попадают
в Excel-ведомость и не выводятся в интерфейсе открытым текстом.
"""
from __future__ import annotations

import copy
import json
import os
import threading
from pathlib import Path
from typing import Any

PROJECT_DIR = Path(__file__).resolve().parent
DEFAULT_CONFIG_PATH = PROJECT_DIR / "config.json"
DEFAULT_DB_PATH = PROJECT_DIR / "protector.db"


def _default_excel_path() -> str:
    """Ищем Яндекс Диск в типовых местах, иначе предлагаем стандартный путь."""
    home = Path.home()
    candidates = [
        home / "YandexDisk" / "PROTECTOR" / "protector_studio.xlsx",
        home / "ЯндексДиск" / "PROTECTOR" / "protector_studio.xlsx",
        home / "Yandex.Disk" / "PROTECTOR" / "protector_studio.xlsx",
        Path("C:/YandexDisk/PROTECTOR/protector_studio.xlsx"),
        Path("D:/YandexDisk/PROTECTOR/protector_studio.xlsx"),
    ]
    for candidate in candidates:
        if candidate.parent.exists():
            return str(candidate)
    return str(candidates[0])


DEFAULT_CONFIG: dict[str, Any] = {
    "studio": {
        "name": "PROTECTOR",
        "tagline": "Студия реставрации дисков и бережного шиномонтажа",
        "city": "Чебоксары",
        "address": "Мясокомбинатский проезд, 14к1",
        "phone": "8 (8352) 59-07-99",
        "warranty": "2 года",
        "work_hours": "Ежедневно, 09:00–20:00",
    },
    "ai": {
        "active_provider": "aitunnel",
        "temperature": 0.35,
        "max_tokens": 1200,
        "providers": {
            "aitunnel": {
                "title": "AI Tunnel",
                "base_url": "https://api.aitunnel.ru/v1",
                "api_key": "",
                "model": "gpt-4o-mini",
                "enabled": True,
            },
            "neurozal": {
                "title": "Neurozal",
                "base_url": "https://api.neurozal.ru/v1",
                "api_key": "",
                "model": "DeepSeek-V4.1-Flash-1017",
                "enabled": True,
            },
        },
    },
    "excel_path": _default_excel_path(),
    "excel": {
        "backup_dir": str(PROJECT_DIR / "backups"),
        "backup_keep": 40,
    },
    "telegram": {
        "bot_token": "",
        "admin_chat_id": "",
    },
    "avito": {
        "client_id": "",
        "client_secret": "",
        "access_token": "",
    },
    "vk": {
        "access_token": "",
        "group_id": "",
        "admin_user_id": "",
    },
    "update_url": "https://raw.githubusercontent.com/protector-studio/releases/main/latest.json",
    "app": {
        "version": "1.0.0",
        "port": 8501,
    },
}


def _deep_merge(base: dict[str, Any], incoming: dict[str, Any]) -> dict[str, Any]:
    result = copy.deepcopy(base)
    for key, value in incoming.items():
        if isinstance(value, dict) and isinstance(result.get(key), dict):
            result[key] = _deep_merge(result[key], value)
        else:
            result[key] = copy.deepcopy(value)
    return result


class ConfigManager:
    """Небольшой потокобезопасный менеджер JSON-конфигурации."""

    def __init__(self, path: str | Path | None = None) -> None:
        env_path = os.environ.get("PROTECTOR_CONFIG")
        self.path = Path(path or env_path or DEFAULT_CONFIG_PATH).expanduser().resolve()
        self._lock = threading.RLock()
        self._config: dict[str, Any] = {}
        self.load()

    # ------------------------------------------------------------------ load
    def load(self) -> dict[str, Any]:
        with self._lock:
            if self.path.exists():
                try:
                    raw = json.loads(self.path.read_text(encoding="utf-8"))
                    if not isinstance(raw, dict):
                        raise ValueError("Корень config.json должен быть объектом")
                    self._config = _deep_merge(DEFAULT_CONFIG, raw)
                except (OSError, json.JSONDecodeError, ValueError):
                    # Повреждённый конфиг не должен останавливать кассу.
                    self._config = copy.deepcopy(DEFAULT_CONFIG)
            else:
                self._config = copy.deepcopy(DEFAULT_CONFIG)
            env_excel = os.environ.get("PROTECTOR_EXCEL_PATH")
            if env_excel:
                self._config["excel_path"] = env_excel
            return copy.deepcopy(self._config)

    def save(self, config: dict[str, Any] | None = None) -> Path:
        with self._lock:
            if config is not None:
                self._config = _deep_merge(DEFAULT_CONFIG, config)
            self.path.parent.mkdir(parents=True, exist_ok=True)
            temp = self.path.with_suffix(self.path.suffix + ".tmp")
            temp.write_text(
                json.dumps(self._config, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            os.replace(temp, self.path)
            return self.path

    # ------------------------------------------------------------------- get
    def all(self) -> dict[str, Any]:
        with self._lock:
            return copy.deepcopy(self._config)

    def get(self, dotted_path: str, default: Any = None) -> Any:
        current: Any = self.all()
        for part in dotted_path.split("."):
            if not isinstance(current, dict) or part not in current:
                return default
            current = current[part]
        return current

    def set(self, dotted_path: str, value: Any) -> None:
        with self._lock:
            parts = dotted_path.split(".")
            current = self._config
            for part in parts[:-1]:
                node = current.get(part)
                if not isinstance(node, dict):
                    node = {}
                    current[part] = node
                current = node
            current[parts[-1]] = value

    # --------------------------------------------------------------- helpers
    @property
    def excel_path(self) -> Path:
        raw = os.environ.get("PROTECTOR_EXCEL_PATH") or self.get("excel_path")
        return Path(str(raw)).expanduser()

    @property
    def db_path(self) -> Path:
        raw = os.environ.get("PROTECTOR_DB")
        return Path(str(raw)).expanduser() if raw else DEFAULT_DB_PATH

    @property
    def backup_dir(self) -> Path:
        raw = self.get("excel.backup_dir")
        return Path(str(raw)).expanduser()

    @property
    def backup_keep(self) -> int:
        try:
            return max(5, int(self.get("excel.backup_keep", 40)))
        except (TypeError, ValueError):
            return 40

    def ensure_runtime_dirs(self) -> None:
        self.excel_path.parent.mkdir(parents=True, exist_ok=True)
        self.backup_dir.mkdir(parents=True, exist_ok=True)

    def provider(self, name: str | None = None) -> dict[str, Any]:
        providers = self.get("ai.providers", {}) or {}
        active = name or self.get("ai.active_provider", "aitunnel")
        value = providers.get(active)
        if not isinstance(value, dict):
            raise KeyError(f"AI-провайдер «{active}» не найден в config.json")
        return {"name": active, **value}

    def update_from_form(self, values: dict[str, Any]) -> None:
        with self._lock:
            for dotted, value in values.items():
                self.set(dotted, value)
            self.save()
