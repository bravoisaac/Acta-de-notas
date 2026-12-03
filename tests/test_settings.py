import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from actas.settings import load_settings, save_settings, settings_path


class SettingsTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.destination = self.root / "datos_privados" / "config.json"
        self.legacy = self.root / "config.json"

    def tearDown(self):
        self.temp.cleanup()

    def test_path_uses_application_data(self):
        with patch.dict(os.environ, {"LOCALAPPDATA": str(self.root / "AppData")}):
            self.assertEqual(settings_path(), self.root / "AppData" / "ActasDeNotas" / "config.json")

    def test_save_remembers_routes_without_visible_sidecar_or_temporary_files(self):
        save_settings(self.destination, "Carpeta de notas", "Acta de egreso.xlsx")
        self.assertEqual(load_settings(self.destination), {"folder": "Carpeta de notas", "target": "Acta de egreso.xlsx"})
        self.assertFalse(self.legacy.exists())
        self.assertEqual(list(self.destination.parent.iterdir()), [self.destination])

    def test_legacy_file_is_read_without_recreating_or_removing_it(self):
        original = json.dumps({"folder": "origen", "target": "acta.xlsx"})
        self.legacy.write_text(original, encoding="utf-8-sig")
        self.assertEqual(load_settings(self.destination, self.legacy), {"folder": "origen", "target": "acta.xlsx"})
        self.assertEqual(self.legacy.read_text(encoding="utf-8-sig"), original)
        self.assertFalse(self.destination.exists())

    def test_new_preferences_take_priority(self):
        self.legacy.write_text(json.dumps({"folder": "vieja", "target": "vieja.xlsx"}), encoding="utf-8")
        save_settings(self.destination, "nueva", "nueva.xlsx")
        self.assertEqual(load_settings(self.destination, self.legacy)["folder"], "nueva")

    def test_invalid_files_do_not_break_startup(self):
        for text in ("{", "[]", '{"folder": null, "target": 123}', '"texto"'):
            self.legacy.write_text(text, encoding="utf-8")
            self.assertEqual(load_settings(self.destination, self.legacy), {})

    def test_failed_update_preserves_preferences_and_cleans_temporary_file(self):
        save_settings(self.destination, "original", "original.xlsx")
        before = self.destination.read_bytes()
        with patch("actas.settings.os.replace", side_effect=PermissionError("sin permiso")):
            with self.assertRaises(PermissionError):
                save_settings(self.destination, "nueva", "nueva.xlsx")
        self.assertEqual(self.destination.read_bytes(), before)
        self.assertEqual(list(self.destination.parent.iterdir()), [self.destination])


if __name__ == "__main__":
    unittest.main()
