"""Preferencias privadas de la aplicación, fuera de la carpeta del acta."""
from __future__ import annotations

import json
import os
from pathlib import Path
import tempfile


def settings_path() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    return base / "ActasDeNotas" / "config.json"


def load_settings(path: Path, legacy_path: Path | None = None) -> dict[str, str]:
    for candidate in (path, legacy_path):
        if candidate is None:
            continue
        try:
            data = json.loads(candidate.read_text(encoding="utf-8-sig"))
        except (OSError, ValueError, UnicodeError):
            continue
        if isinstance(data, dict) and all(isinstance(data.get(key), str) for key in ("folder", "target")):
            return {key: data[key] for key in ("folder", "target")}
    return {}


def save_settings(path: Path, folder: str, target: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    handle, name = tempfile.mkstemp(prefix=".preferencias-", dir=path.parent)
    temporary = Path(name)
    try:
        with os.fdopen(handle, "w", encoding="utf-8") as stream:
            json.dump({"folder": folder, "target": target}, stream, ensure_ascii=False, indent=2)
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)
