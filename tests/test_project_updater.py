"""ZIP updater regressions; all installs and downloads are temporary/mocked."""
from __future__ import annotations

import io
import os
import stat
import sys
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

PROJECT = Path(__file__).resolve().parents[1]
if str(PROJECT) not in sys.path:
    sys.path.insert(0, str(PROJECT))

import project_updater as updater


class ProjectUpdaterTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="project_updater_test_")
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)
        self.root = self.directory / "installation"
        self.root.mkdir()
        self.archive = self.directory / "update.zip"
        self.required = {
            "kassa_desktop/app.py": b"# updated kassa\n",
            "avito_daemon.py": b"# updated avito\n",
            "bot_brain.py": b"# updated brain\n",
            "pricelist.txt": "Новый прайс".encode("utf-8"),
        }
        self.assertEqual(set(self.required), updater.REQUIRED, "Fixture must contain the complete required project")

    def write(self, name, contents):
        path = self.root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(contents)
        return path

    def bundle(self, *, extra=(), prefix="protector-studio-main/", required=None):
        with zipfile.ZipFile(self.archive, "w") as archive:
            for name, content in (self.required if required is None else required).items():
                archive.writestr(prefix + name, content)
            for name, content in extra:
                if isinstance(name, zipfile.ZipInfo):
                    archive.writestr(name, content)
                else:
                    archive.writestr(prefix + name, content)
        return self.archive

    def test_complete_github_zip_updates_files_and_backs_up_originals(self):
        originals = {name: b"original:" + name.encode() for name in self.required}
        for name, content in originals.items():
            self.write(name, content)
        unrelated = self.write("local_notes.txt", b"keep local notes")
        archive = self.bundle(extra=[("tg_bot/new_module.py", b"# new module\n")])
        result = updater.apply_archive(archive, self.root)
        self.assertEqual(result["files"], len(self.required) + 1)
        self.assertTrue(result["restart_required"])
        backup = Path(result["backup_dir"])
        self.assertTrue(backup.is_relative_to((self.root / "backups").resolve()))
        for name, content in self.required.items():
            self.assertEqual((self.root / name).read_bytes(), content)
            self.assertEqual((backup / name).read_bytes(), originals[name])
        self.assertEqual((self.root / "tg_bot/new_module.py").read_bytes(), b"# new module\n")
        self.assertEqual(unrelated.read_bytes(), b"keep local notes")

    def test_flat_archive_is_supported(self):
        updater.apply_archive(self.bundle(prefix=""), self.root)
        for name, content in self.required.items():
            self.assertEqual((self.root / name).read_bytes(), content)

    def test_config_database_sidecars_locks_and_browser_profile_are_preserved(self):
        protected = [
            "config.json", "tg_bot/config.json", "tg_bot/tg_config.json",
            "kassa_desktop/kassa.db", "kassa_desktop/kassa.db-wal", "kassa_desktop/kassa.db-shm",
            "kassa_desktop/kassa.db-journal", "other.DB", "runtime.lock", "tg_bot/polling.lock",
            "avito_profile/Default/Cookies", "avito_profile/Default/Preferences",
            "tg_bot/custom_profile/session.json", ".env", ".env.local",
            "sample_studio.xlsx", "backups/snapshot.py", "data/state.json", ".venv/pyvenv.cfg",
        ]
        for name in protected:
            self.write(name, b"local secret or state")
        result = updater.apply_archive(self.bundle(extra=[(name, b"archive replacement") for name in protected]), self.root)
        self.assertEqual(result["files"], len(self.required))
        for name in protected:
            with self.subTest(name=name):
                self.assertEqual((self.root / name).read_bytes(), b"local secret or state")
                self.assertFalse((Path(result["backup_dir"]) / name).exists())

    def test_missing_required_files_rejected_before_changing_project(self):
        existing = self.write("avito_daemon.py", b"old source")
        incomplete = {name: content for name, content in self.required.items() if name != "bot_brain.py"}
        with self.assertRaises(ValueError):
            updater.apply_archive(self.bundle(required=incomplete), self.root)
        self.assertEqual(existing.read_bytes(), b"old source")
        self.assertFalse((self.root / "backups").exists())
        self.assertFalse((self.root / "kassa_desktop").exists())

    def test_malicious_paths_rejected_even_alongside_complete_project(self):
        old = self.write("avito_daemon.py", b"old source")
        malicious = [
            "../escaped.py", "../../escaped.py", "nested/../../../escaped.py",
            r"..\escaped.py", "/absolute.py", r"C:\escaped.py", "target.py:stream",
        ]
        for name in malicious:
            with self.subTest(path=name):
                # Absolute paths are deliberately added without a GitHub prefix.
                archive = self.bundle(prefix="", extra=[(name, b"malicious")])
                with self.assertRaises(ValueError):
                    updater.apply_archive(archive, self.root)
                self.assertEqual(old.read_bytes(), b"old source")
                self.assertFalse((self.root / "backups").exists())
                self.assertFalse((self.directory / "escaped.py").exists())

    def test_symlink_zip_member_rejected_before_any_install(self):
        old = self.write("avito_daemon.py", b"old source")
        link = zipfile.ZipInfo("protector-studio-main/linked.py")
        link.create_system = 3
        link.external_attr = (stat.S_IFLNK | 0o777) << 16
        archive = self.bundle(extra=[(link, "../../outside.py")])
        with self.assertRaisesRegex(ValueError, "Символические"):
            updater.apply_archive(archive, self.root)
        self.assertEqual(old.read_bytes(), b"old source")
        self.assertFalse((self.root / "backups").exists())
        self.assertFalse((self.directory / "outside.py").exists())

    def test_existing_symlink_cannot_redirect_install_outside_root(self):
        outside = self.directory / "outside"
        outside.mkdir()
        sentinel = outside / "new_module.py"
        sentinel.write_bytes(b"outside original")
        link = self.root / "linked"
        try:
            link.symlink_to(outside, target_is_directory=True)
        except OSError as exc:
            self.skipTest(f"OS does not permit creating a test directory symlink: {exc}")
        self.addCleanup(link.unlink)
        archive = self.bundle(extra=[("linked/new_module.py", b"must not escape")])
        with self.assertRaises(ValueError):
            updater.apply_archive(archive, self.root)
        self.assertEqual(sentinel.read_bytes(), b"outside original")
        self.assertFalse((self.root / "backups").exists())

    def test_case_insensitive_duplicate_paths_rejected_before_install(self):
        old = self.write("avito_daemon.py", b"old source")
        archive = self.bundle(extra=[("BOT_BRAIN.PY", b"ambiguous replacement")])
        with self.assertRaisesRegex(ValueError, "Повторяющийся"):
            updater.apply_archive(archive, self.root)
        self.assertEqual(old.read_bytes(), b"old source")
        self.assertFalse((self.root / "backups").exists())

    def test_replace_failure_rolls_back_existing_files_and_removes_new_files(self):
        originals = {name: b"original:" + name.encode() for name in self.required}
        for name, content in originals.items():
            self.write(name, content)
        archive = self.bundle(extra=[("new_module.py", b"brand new"), ("last_module.py", b"fail here")])
        real_replace = os.replace
        replaced = []

        def fail_last(source, target):
            target = Path(target)
            if target.name == "last_module.py":
                raise OSError("injected replace failure")
            real_replace(source, target)
            replaced.append(target)

        with patch.object(updater.os, "replace", side_effect=fail_last):
            with self.assertRaisesRegex(OSError, "injected replace failure"):
                updater.apply_archive(archive, self.root)
        self.assertEqual(len(replaced), len(self.required) + 1)
        for name, content in originals.items():
            self.assertEqual((self.root / name).read_bytes(), content)
        self.assertFalse((self.root / "new_module.py").exists())
        self.assertFalse((self.root / "last_module.py").exists())
        backups = list((self.root / "backups").glob("update_*"))
        self.assertEqual(len(backups), 1)
        for name, content in originals.items():
            self.assertEqual((backups[0] / name).read_bytes(), content)

    def test_mock_download_installs_complete_zip_into_temporary_root(self):
        archive_bytes = self.bundle().read_bytes()
        real_apply = updater.apply_archive
        observed_archives = []

        def temporary_install(path):
            observed_archives.append(Path(path))
            self.assertEqual(Path(path).read_bytes(), archive_bytes)
            return real_apply(path, self.root)

        with patch.object(updater, "urlopen", return_value=io.BytesIO(archive_bytes)) as download, patch.object(
            updater, "apply_archive", side_effect=temporary_install
        ), patch.object(updater, "_UPDATE_LOCK", threading.Lock()):
            result = updater.update_project()
        download.assert_called_once_with(updater.UPDATE_URL, timeout=90)
        self.assertEqual(result["files"], len(self.required))
        self.assertEqual((self.root / "avito_daemon.py").read_bytes(), self.required["avito_daemon.py"])
        self.assertFalse(observed_archives[0].exists(), "Downloaded ZIP must be cleaned up")

    def test_download_failure_releases_update_lock_and_never_installs(self):
        lock = threading.Lock()
        with patch.object(updater, "_UPDATE_LOCK", lock), patch.object(
            updater, "urlopen", side_effect=OSError("offline")
        ), patch.object(updater, "apply_archive") as install:
            with self.assertRaisesRegex(OSError, "offline"):
                updater.update_project()
            self.assertFalse(lock.locked())
            install.assert_not_called()
        self.assertEqual(list(self.root.iterdir()), [])

    def test_second_update_exits_before_downloading(self):
        lock = threading.Lock()
        lock.acquire()
        self.addCleanup(lock.release)
        with patch.object(updater, "_UPDATE_LOCK", lock), patch.object(updater, "urlopen") as download:
            with self.assertRaisesRegex(RuntimeError, "уже выполняется"):
                updater.update_project()
            download.assert_not_called()


if __name__ == "__main__":
    unittest.main()
