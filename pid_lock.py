"""Cross-platform advisory PID locks; keep the returned handle alive while running."""
from __future__ import annotations

import errno
import json
import os
from pathlib import Path
from typing import BinaryIO

if os.name == "nt":
    import msvcrt
else:
    import fcntl


class PidLock:
    """Own an OS lock until close() or context manager exit (never unlink the file)."""

    def __init__(self, path: Path, handle: BinaryIO) -> None:
        self.path = path
        self._handle = handle

    def close(self) -> None:
        if self._handle.closed:
            return
        try:
            self._handle.seek(0)
            if os.name == "nt":
                msvcrt.locking(self._handle.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                fcntl.flock(self._handle.fileno(), fcntl.LOCK_UN)
        finally:
            self._handle.close()

    def __enter__(self) -> PidLock:
        return self

    def __exit__(self, *_exc) -> None:
        self.close()


def acquire_pid_lock(path: str | Path) -> PidLock | None:
    """Return a retained lock with JSON PID metadata, or None if already held.

    A stale PID file is harmless: ownership is decided by the OS, not its contents.
    Other I/O failures propagate so callers cannot accidentally start unlocked.
    """
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    descriptor = os.open(str(path), os.O_RDWR | os.O_CREAT, 0o600)
    handle = os.fdopen(descriptor, "r+b", buffering=0)
    try:
        if os.name == "nt":
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError as exc:
        handle.close()
        if exc.errno in (errno.EACCES, errno.EAGAIN, errno.EDEADLK):
            return None
        raise
    lock = PidLock(path, handle)
    try:
        metadata = json.dumps({"pid": os.getpid()}).encode("utf-8") + b"\n"
        handle.write(metadata)
        handle.truncate()
        os.fsync(handle.fileno())
    except BaseException:
        lock.close()
        raise
    return lock
