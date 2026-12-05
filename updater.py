"""Удалённое обновление приложения PROTECTOR.

Обновление скачивает ZIP-архив с новой версией, проверяет его целостность и
распаковывает поверх кода. Данные (config.json, protector.db, backups,
Excel-ведомость) никогда не перезаписываются.
"""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import tempfile
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import requests

from config_manager import ConfigManager

PROJECT_DIR = Path(__file__).resolve().parent
PROTECTED_FILES = {"config.json", "protector.db", "protector.db-wal", "protector.db-shm"}
PROTECTED_DIRS = {".venv", "backups", "__pycache__", ".git", ".streamlit", "tests"}
REQUIRED_FILES = {"app.py", "database.py", "excel_sync.py", "ai_consultant.py"}
PENDING_MARKER = PROJECT_DIR / ".update_pending.json"


@dataclass
class UpdateInfo:
    available: bool
    current: str
    latest: str = ""
    notes: str = ""
    url: str = ""
    published_at: str = ""
    error: str = ""

    def as_dict(self) -> dict[str, Any]:
        return self.__dict__.copy()


class Updater:
    def __init__(self, config: ConfigManager, project_dir: Path | None = None) -> None:
        self.config = config
        self.project_dir = Path(project_dir or PROJECT_DIR).resolve()

    @property
    def update_url(self) -> str:
        return str(self.config.get("update_url", "") or "").strip()

    @property
    def current_version(self) -> str:
        return str(self.config.get("app.version", "1.0.0"))

    @staticmethod
    def _parse_version(value: str) -> tuple[int, ...]:
        numbers = []
        for part in str(value).replace("-", ".").split("."):
            digits = "".join(ch for ch in part if ch.isdigit())
            numbers.append(int(digits) if digits else 0)
        return tuple(numbers)

    def check(self, manifest: dict[str, Any] | None = None) -> UpdateInfo:
        if manifest is None:
            if not self.update_url:
                return UpdateInfo(False, self.current_version, error="URL обновления не задан")
            try:
                response = requests.get(self.update_url, timeout=20)
                response.raise_for_status()
                manifest = response.json()
            except (requests.RequestException, ValueError) as exc:
                return UpdateInfo(
                    False, self.current_version, error=f"{type(exc).__name__}: {exc}"[:300]
                )
        latest = str(manifest.get("version") or "").strip()
        if not latest:
            return UpdateInfo(False, self.current_version, error="В манифесте нет поля version")
        available = self._parse_version(latest) > self._parse_version(self.current_version)
        return UpdateInfo(
            available=available,
            current=self.current_version,
            latest=latest,
            notes=str(manifest.get("notes") or ""),
            url=str(manifest.get("url") or ""),
            published_at=str(manifest.get("published_at") or ""),
        )

    def download(self, url: str, destination: Path | None = None) -> Path:
        if not url:
            raise ValueError("Не указан URL архива обновления")
        target = Path(destination) if destination else Path(tempfile.mkdtemp()) / "protector_update.zip"
        target.parent.mkdir(parents=True, exist_ok=True)
        response = requests.get(url, timeout=120, stream=True)
        response.raise_for_status()
        with target.open("wb") as handle:
            for chunk in response.iter_content(chunk_size=65536):
                if chunk:
                    handle.write(chunk)
        if target.stat().st_size < 1024:
            raise ValueError("Архив обновления подозрительно мал")
        return target

    @staticmethod
    def sha256(path: Path) -> str:
        digest = hashlib.sha256()
        with path.open("rb") as handle:
            for chunk in iter(lambda: handle.read(65536), b""):
                digest.update(chunk)
        return digest.hexdigest()

    def _validate_archive(self, archive: Path) -> list[str]:
        if not zipfile.is_zipfile(archive):
            raise ValueError("Файл обновления не является ZIP-архивом")
        with zipfile.ZipFile(archive) as bundle:
            names = [name.replace("\\", "/") for name in bundle.namelist()]
            for name in names:
                if name.startswith("/") or ".." in Path(name).parts:
                    raise ValueError(f"Небезопасный путь в архиве: {name}")
            roots = {name.split("/", 1)[0] for name in names if "/" in name}
            prefix = ""
            if roots and not any(name in REQUIRED_FILES for name in names):
                # Архив может содержать одну вложенную папку — поддерживаем и это.
                candidates = [
                    root
                    for root in roots
                    if f"{root}/app.py" in names and f"{root}/database.py" in names
                ]
                if not candidates:
                    raise ValueError("В архиве нет app.py и database.py")
                prefix = candidates[0] + "/"
            missing = {f for f in REQUIRED_FILES if f"{prefix}{f}" not in names}
            if missing:
                raise ValueError("В архиве отсутствуют файлы: " + ", ".join(sorted(missing)))
            return names

    def apply(self, archive: Path, expected_sha256: str = "") -> dict[str, Any]:
        if expected_sha256 and self.sha256(archive) != expected_sha256.lower():
            raise ValueError("Контрольная сумма архива не совпала")
        names = self._validate_archive(archive)
        prefix = ""
        if "app.py" not in names and "app.py" not in {n.split("/")[-1] for n in names}:
            prefix = next((n.split("/", 1)[0] + "/" for n in names if n.endswith("/app.py")), "")
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_root = self.project_dir / "backups" / f"update_{stamp}"
        backup_root.mkdir(parents=True, exist_ok=True)
        restored = 0
        with zipfile.ZipFile(archive) as bundle:
            for name in names:
                if name.endswith("/"):
                    continue
                relative = name[len(prefix) :] if prefix and name.startswith(prefix) else name
                if not relative:
                    continue
                target = (self.project_dir / relative).resolve()
                if not target.is_relative_to(self.project_dir):
                    raise ValueError(f"Путь вне проекта: {relative}")
                if target.name in PROTECTED_FILES or any(
                    part in PROTECTED_DIRS for part in Path(relative).parts
                ):
                    continue
                if not target.suffix and target.is_dir():
                    continue
                if target.exists() and target.is_file() and target.suffix in {".py", ".bat", ".txt", ".md", ".json"}:
                    backup_path = backup_root / relative
                    backup_path.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(target, backup_path)
                    restored += 1
                target.parent.mkdir(parents=True, exist_ok=True)
                with bundle.open(name) as source, target.open("wb") as destination:
                    shutil.copyfileobj(source, destination)
        PENDING_MARKER.write_text(
            json.dumps(
                {"applied_at": datetime.now().isoformat(timespec="seconds"), "files": restored},
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        return {
            "applied": True,
            "files": len(names),
            "backed_up": restored,
            "backup_dir": str(backup_root),
            "restart_required": True,
        }

    def restart_hint(self) -> str:
        if os.name == "nt":
            return "Закройте окно приложения и запустите start_windows.bat — обновление подхватится."
        return "Перезапустите приложение, чтобы обновиться."


__all__ = ["Updater", "UpdateInfo", "PROJECT_DIR"]


def _cli(argv: list[str] | None = None) -> int:
    """CLI для update_windows.bat: `python updater.py [--apply] [--url URL]`."""
    import argparse
    import sys

    parser = argparse.ArgumentParser(description="Обновление PROTECTOR")
    parser.add_argument("--apply", action="store_true", help="скачать и установить обновление")
    parser.add_argument("--url", default="", help="прямой URL ZIP-архива")
    parser.add_argument("--config", default="", help="путь к config.json")
    args = parser.parse_args(argv)

    config = ConfigManager(args.config or None)
    updater = Updater(config)
    info = updater.check()
    if info.error:
        print(f"[!] Не удалось проверить обновление: {info.error}")
        return 1
    print(f"[i] Установлено: {info.current} · доступно: {info.latest}")
    if info.notes:
        print(f"[i] {info.notes}")
    if not info.available:
        print("[=] Обновление не требуется.")
        return 0
    if not args.apply:
        print("[i] Запустите update_windows.bat с флагом --apply, чтобы установить.")
        return 0
    archive = updater.download(args.url or info.url)
    result = updater.apply(archive)
    print(f"[+] Обновление установлено. Файлов: {result['files']}")
    print(f"[+] Резервная копия: {result['backup_dir']}")
    print(f"[i] {updater.restart_hint()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(_cli())

