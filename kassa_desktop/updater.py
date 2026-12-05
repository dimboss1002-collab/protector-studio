"""Удалённое обновление приложения PROTECTOR Kassa.

Обновление скачивает ZIP-архив последней версии с GitHub, проверяет его и
распаковывает поверх кода. Данные (sample_studio.xlsx, config.json, backups/)
никогда не перезаписываются.

Точка раздачи обновлений:
  "update_url": "https://github.com/dimboss1002-collab/protector-kassa-updates/raw/main/protector-kassa.zip"
"""
from __future__ import annotations

import json
import os
import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import requests

APP_NAME = "PROTECTOR Kassa"
APP_VERSION = "1.0.0"
GITHUB_USER = "dimboss1002-collab"
GITHUB_REPO = "protector-kassa-updates"
UPDATE_URL = (
    f"https://github.com/{GITHUB_USER}/{GITHUB_REPO}/raw/main/protector-kassa.zip"
)
PROJECT_DIR = Path(__file__).resolve().parent

PROTECTED_FILES = {"config.json", "sample_studio.xlsx"}
PROTECTED_DIRS = {".venv", "backups", "__pycache__", ".git", ".streamlit", "tests"}
REQUIRED_FILES = {"app.py", "excel_sync.py", "updater.py"}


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
    def __init__(self, project_dir: Path | None = None) -> None:
        self.project_dir = Path(project_dir or PROJECT_DIR).resolve()
        self.update_url = UPDATE_URL
        self.current_version = (self._config().get("app", {}).get("version") or APP_VERSION)

    # ------------------------------------------------------------- config
    def _config(self) -> dict[str, Any]:
        cfg = self.project_dir / "config.json"
        if cfg.exists():
            try:
                return json.loads(cfg.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                return {}
        return {}

    @staticmethod
    def _parse_version(value: str) -> tuple[int, ...]:
        numbers: list[int] = []
        for part in str(value).replace("-", ".").split("."):
            digits = "".join(ch for ch in part if ch.isdigit())
            numbers.append(int(digits) if digits else 0)
        return tuple(numbers)

    # -------------------------------------------------------------- check
    def check(self) -> UpdateInfo:
        try:
            archive = self.download(self.update_url, _temp_archive())
        except Exception as exc:  # noqa: BLE001
            return UpdateInfo(False, self.current_version, error=f"{type(exc).__name__}: {exc}"[:300])
        try:
            latest, notes = self._version_from_archive(archive)
        finally:
            _remove(archive)
        if not latest:
            return UpdateInfo(False, self.current_version, error="В архиве нет metadata версии")
        available = self._parse_version(latest) > self._parse_version(self.current_version)
        return UpdateInfo(available=available, current=self.current_version,
                          latest=latest, notes=notes, url=self.update_url)

    @staticmethod
    def _version_from_archive(archive: Path) -> tuple[str, str]:
        with zipfile.ZipFile(archive) as bundle:
            names = [n.replace("\\", "/") for n in bundle.namelist()]
            for candidate in ("version.json", "metadata.json"):
                hit = next((n for n in names if n.replace("\\", "/").endswith(candidate)), None)
                if hit:
                    data = json.loads(bundle.read(hit).decode("utf-8"))
                    return str(data.get("version") or ""), str(data.get("notes") or "")
        # Запасной вариант: имя файла/папки содержит версию.
        m = re.search(r"protector-kassa-?v?(\d[\w.]*)\.zip", archive.name)
        return (m.group(1) if m else ""), ""

    # ----------------------------------------------------------- download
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
        if not zipfile.is_zipfile(target):
            raise ValueError("Полученный файл не является ZIP-архивом")
        if target.stat().st_size < 1024:
            raise ValueError("Архив обновления подозрительно мал")
        return target

    # -------------------------------------------------------------- apply
    def _validate(self, archive: Path) -> tuple[list[str], str]:
        with zipfile.ZipFile(archive) as bundle:
            names = [n.replace("\\", "/") for n in bundle.namelist()]
        for name in names:
            if name.startswith("/") or ".." in Path(name).parts:
                raise ValueError(f"Небезопасный путь в архиве: {name}")
        prefix = ""
        if not any(n.endswith("/app.py") or n == "app.py" for n in names):
            roots = {n.split("/", 1)[0] for n in names if "/" in n}
            candidates = [r for r in roots if f"{r}/app.py" in names]
            if not candidates:
                raise ValueError("В архиве отсутствует app.py")
            prefix = candidates[0] + "/"
        missing = {f for f in REQUIRED_FILES if f"{prefix}{f}" not in names}
        if missing:
            raise ValueError("В архиве отсутствуют файлы: " + ", ".join(sorted(missing)))
        return names, prefix

    def apply(self, archive: Path, expected_sha256: str = "") -> dict[str, Any]:
        if expected_sha256 and self._sha256(archive) != expected_sha256.lower():
            raise ValueError("Контрольная сумма архива не совпала")
        names, prefix = self._validate(archive)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_root = self.project_dir / "backups" / f"update_{stamp}"
        backup_root.mkdir(parents=True, exist_ok=True)
        backed_up = 0
        written = 0
        with zipfile.ZipFile(archive) as bundle:
            for name in names:
                if name.endswith("/"):
                    continue
                relative = name[len(prefix):] if prefix and name.startswith(prefix) else name
                if not relative:
                    continue
                target = (self.project_dir / relative).resolve()
                if not str(target).startswith(str(self.project_dir)):
                    raise ValueError(f"Путь вне проекта: {relative}")
                if target.name in PROTECTED_FILES or any(
                    part in PROTECTED_DIRS for part in Path(relative).parts
                ):
                    continue
                if target.name == self.project_dir.name:
                    continue
                target.parent.mkdir(parents=True, exist_ok=True)
                if target.exists() and target.is_file():
                    bak = backup_root / relative
                    bak.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(target, bak)
                    backed_up += 1
                with bundle.open(name) as src, target.open("wb") as dst:
                    shutil.copyfileobj(src, dst)
                written += 1
        return {"applied": True, "files": written, "backed_up": backed_up,
                "backup_dir": str(backup_root), "restart_required": True}

    @staticmethod
    def _sha256(path: Path) -> str:
        import hashlib
        digest = hashlib.sha256()
        with path.open("rb") as handle:
            for chunk in iter(lambda: handle.read(65536), b""):
                digest.update(chunk)
        return digest.hexdigest()

    def restart_hint(self) -> str:
        if os.name == "nt":
            return "Закройте окно и запустите start_windows.bat — обновление применится."
        return "Перезапустите приложение, чтобы обновиться."


def _temp_archive() -> Path:
    return Path(tempfile.mkdtemp()) / "protector_kassa_update.zip"


def _remove(path: Path) -> None:
    try:
        path.unlink()
        path.parent.rmdir()
    except OSError:
        pass


__all__ = ["Updater", "UpdateInfo", "UPDATE_URL", "APP_VERSION", "PROJECT_DIR"]


def _cli(argv: list[str] | None = None) -> int:
    import argparse
    import sys

    parser = argparse.ArgumentParser(description="Обновление PROTECTOR Kassa")
    parser.add_argument("--apply", action="store_true", help="скачать и установить обновление")
    parser.add_argument("--url", default="", help="прямой URL ZIP-архива")
    args = parser.parse_args(argv)
    updater = Updater()
    info = updater.check()
    if info.error:
        print(f"[!] Ошибка проверки: {info.error}")
        return 1
    print(f"[i] Установлено: {info.current} · доступно: {info.latest}")
    if info.notes:
        print(f"[i] {info.notes}")
    if not info.available:
        print("[=] Обновление не требуется.")
        return 0
    if not args.apply:
        print("[i] Запустите с флагом --apply, чтобы установить обновление.")
        return 0
    archive = updater.download(args.url or info.url)
    try:
        result = updater.apply(archive)
    finally:
        _remove(archive)
    print(f"[+] Обновление установлено. Файлов: {result['files']}")
    print(f"[+] Резервная копия: {result['backup_dir']}")
    print(f"[i] {updater.restart_hint()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(_cli())