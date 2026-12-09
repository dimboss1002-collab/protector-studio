"""Install the studio repository's main ZIP, preserving local data and rollback copies."""
from __future__ import annotations

import os
import shutil
import stat
import tempfile
import threading
import zipfile
from datetime import datetime
from pathlib import Path, PurePosixPath
from urllib.request import urlopen

ROOT = Path(__file__).resolve().parent
UPDATE_URL = 'https://github.com/dimboss1002-collab/protector-studio/archive/refs/heads/main.zip'
_UPDATE_LOCK = threading.Lock()
PROTECTED_DIRS = {'.git', '.venv', 'venv', '__pycache__', 'avito_profile', 'playwright', 'browser_data', 'backups', 'data'}
PROTECTED_SUFFIXES = {'.db', '.sqlite', '.sqlite3', '.lock', '.xlsx', '.log', '.bak', '.pid'}
REQUIRED = {'kassa_desktop/app.py', 'avito_daemon.py', 'bot_brain.py', 'pricelist.txt'}


def protected(relative: Path) -> bool:
    parts = [part.lower() for part in relative.parts]
    name = parts[-1]
    return (any(part in PROTECTED_DIRS or 'profile' in part for part in parts[:-1])
            or name in {'config.json', 'handover_chats.json', 'processed_avito_chats.json'} or name.endswith('_config.json')
            or name.startswith('.env') or relative.suffix.lower() in PROTECTED_SUFFIXES
            or any(name.endswith(suffix) for suffix in ('.db-wal', '.db-shm', '.db-journal')))


def apply_archive(archive: Path, root: Path = ROOT) -> dict:
    """Validate every entry before writing; stage files and roll back on write failure."""
    root = Path(root).resolve()
    with tempfile.TemporaryDirectory(prefix='.protector_update_', dir=root) as temporary:
        stage = Path(temporary)
        with zipfile.ZipFile(archive) as bundle:
            files = [info for info in bundle.infolist() if not info.is_dir()]
            if not files or sum(info.file_size for info in files) > 200 * 1024 * 1024:
                raise ValueError('Пустой или слишком большой архив обновления')
            paths = []
            for info in files:
                path = PurePosixPath(info.filename.replace('\\', '/'))
                if path.is_absolute() or '..' in path.parts or any(':' in p for p in path.parts):
                    raise ValueError('Небезопасный путь в ZIP')
                if stat.S_ISLNK(info.external_attr >> 16):
                    raise ValueError('Символические ссылки в ZIP запрещены')
                paths.append((info, path))
            prefix = ''
            names = {str(path) for _, path in paths}
            if not REQUIRED.issubset(names):
                roots = {path.parts[0] for _, path in paths}
                if len(roots) != 1:
                    raise ValueError('В архиве отсутствуют файлы проекта')
                prefix = next(iter(roots)) + '/'
                names = {name[len(prefix):] for name in names}
                if not REQUIRED.issubset(names):
                    raise ValueError('В архиве отсутствуют файлы проекта')
            selected = []
            seen = set()
            for info, path in paths:
                relative = Path(str(path)[len(prefix):])
                if protected(relative):
                    continue
                key = relative.as_posix().lower()
                if key in seen:
                    raise ValueError('Повторяющийся путь в ZIP')
                seen.add(key)
                target = (root / relative).resolve()
                if not target.is_relative_to(root):
                    raise ValueError('Путь обновления выходит из проекта')
                if protected(target.relative_to(root)):
                    raise ValueError('Ссылка ведёт к защищённым данным')
                staged = stage / 'new' / relative
                staged.parent.mkdir(parents=True, exist_ok=True)
                with bundle.open(info) as source, staged.open('wb') as destination:
                    shutil.copyfileobj(source, destination)
                selected.append((relative, target, staged))
        backup = root / 'backups' / ('update_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f'))
        backup.mkdir(parents=True, exist_ok=True)
        written = []
        try:
            # All original files are copied before replacing any source.
            for relative, target, _ in selected:
                if target.exists():
                    saved = backup / relative
                    saved.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(target, saved)
            for relative, target, staged in selected:
                target.parent.mkdir(parents=True, exist_ok=True)
                os.replace(staged, target)
                written.append((relative, target))
        except Exception:
            for relative, target in reversed(written):
                saved = backup / relative
                if saved.exists():
                    shutil.copy2(saved, target)
                else:
                    target.unlink(missing_ok=True)
            raise
    return {'files': len(selected), 'backup_dir': str(backup), 'restart_required': True,
            'message': 'Файлы обновлены. Перезапустите Кассу и работающих ботов.'}


def update_project() -> dict:
    if not _UPDATE_LOCK.acquire(blocking=False):
        raise RuntimeError('Обновление уже выполняется')
    try:
        with tempfile.TemporaryDirectory(prefix='protector_download_') as temporary:
            archive = Path(temporary) / 'main.zip'
            with urlopen(UPDATE_URL, timeout=90) as response, archive.open('wb') as output:
                size = 0
                while chunk := response.read(65536):
                    size += len(chunk)
                    if size > 100 * 1024 * 1024:
                        raise ValueError('Архив превышает 100 МБ')
                    output.write(chunk)
            return apply_archive(archive)
    finally:
        _UPDATE_LOCK.release()
