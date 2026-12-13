from __future__ import annotations

import json
from pathlib import Path

from .database import db_path


def settings_path() -> Path:
    return db_path().parent / "settings.json"


def load_settings() -> dict:
    path = settings_path()
    payload = {"use_subcategory": True}
    if not path.exists():
        return payload
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return payload
    if isinstance(raw, dict) and isinstance(raw.get("use_subcategory"), bool):
        payload["use_subcategory"] = raw["use_subcategory"]
    return payload


def save_settings(payload: dict) -> dict:
    current = load_settings()
    if "use_subcategory" in payload:
        current["use_subcategory"] = bool(payload["use_subcategory"])
    path = settings_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(current, ensure_ascii=False, indent=2), encoding="utf-8")
    return current
