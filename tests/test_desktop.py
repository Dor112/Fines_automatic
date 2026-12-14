from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from fines import settings


class DesktopTests(unittest.TestCase):
    def test_portable_zip_only_contains_the_executable(self):
        from build_exe import package_portable
        from zipfile import ZipFile

        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / "config.toml").write_text("private")
            (folder / "state.sqlite3").touch()
            exe = folder / "Fines.exe"
            exe.write_bytes(b"test build")
            package_portable(exe)
            with ZipFile(folder / "Fines-Windows.zip") as archive:
                self.assertEqual(archive.namelist(), ["Fines.exe"])
                self.assertEqual(archive.read("Fines.exe"), exe.read_bytes())

    def test_external_config_and_project_dist(self):
        from desktop import default_config

        with tempfile.TemporaryDirectory() as tmp:
            home = Path(tmp).resolve()
            dist = home / "dist"
            dist.mkdir()
            exe = dist / "Fines.exe"
            self.assertEqual(default_config(exe, home), home / "FinesAutomation" / "config.toml")
            (home / "fines").mkdir()
            (home / "Fines_GUI.cmd").touch()
            self.assertEqual(default_config(exe, home), home / "config.toml")
            (dist / "config.toml").touch()
            self.assertEqual(default_config(exe, home), dist / "config.toml")

    def test_bundle_defaults_do_not_override_explicit_template_files(self):
        with tempfile.TemporaryDirectory() as tmp, patch.object(settings.sys, "frozen", True, create=True):
            config = Path(tmp) / "config.toml"
            self.assertTrue(settings.template_path(config, {}).is_file())
            self.assertEqual(settings.template_path(config, {"templates": "custom.json"}), Path(tmp) / "custom.json")
            external = Path(tmp) / "templates.json"
            external.touch()
            self.assertEqual(settings.template_path(config, {}), external)
