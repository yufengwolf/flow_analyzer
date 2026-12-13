from __future__ import annotations

import hashlib
import json
from datetime import datetime
from pathlib import Path

from sqlalchemy import or_
from sqlalchemy.orm import Session

from .database import db_path
from .models import Category, CategoryKeyword, FamilyAccount
from .taxonomy import SEED


def _taxonomy_stamp() -> str:
    parts = []
    for name in ("categories.json", "keywords.json", "channels.json", "platform_map.json", "family_accounts.json"):
        path = SEED / name
        parts.append(path.read_text(encoding="utf-8") if path.exists() else "")
    return hashlib.sha256("\n".join(parts).encode("utf-8")).hexdigest()


def applied_backup_path() -> Path:
    return db_path().parent / "last-applied-rules.json"


def current_rules_snapshot(session: Session) -> dict:
    categories = []
    for cat in session.query(Category).order_by(Category.sort, Category.id).all():
        words = [
            row.word
            for row in session.query(CategoryKeyword)
            .filter(
                or_(
                    CategoryKeyword.category == cat.name,
                    CategoryKeyword.category.like(f"{cat.name}/%"),
                )
            )
            .order_by(CategoryKeyword.sort, CategoryKeyword.id)
            .all()
        ]
        categories.append({"category": cat.name, "words": words})
    family = [
        row.name for row in session.query(FamilyAccount).order_by(FamilyAccount.name, FamilyAccount.id).all()
    ]
    payload = {"categories": categories, "family": family, "taxonomy": _taxonomy_stamp()}
    encoded = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return {
        "fingerprint": hashlib.sha256(encoded.encode("utf-8")).hexdigest(),
        "applied_at": datetime.now().isoformat(sep=" ", timespec="seconds"),
        "categories": categories,
        "family": family,
    }


def load_applied_backup() -> dict | None:
    path = applied_backup_path()
    if not path.exists():
        return None
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None
    return payload if isinstance(payload, dict) else None


def save_applied_snapshot(session: Session) -> dict:
    snapshot = current_rules_snapshot(session)
    path = applied_backup_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(snapshot, ensure_ascii=False, indent=2), encoding="utf-8")
    return snapshot


def apply_if_rules_changed(session: Session) -> dict:
    from .classify import reclassify_all

    current = current_rules_snapshot(session)
    previous = load_applied_backup()
    if previous and previous.get("fingerprint") == current["fingerprint"]:
        return {
            "changed": False,
            "reclassified": 0,
            "fingerprint": current["fingerprint"],
            "applied_at": previous.get("applied_at"),
        }
    updated = reclassify_all(session)
    saved = save_applied_snapshot(session)
    return {
        "changed": True,
        "reclassified": updated,
        "fingerprint": saved["fingerprint"],
        "applied_at": saved["applied_at"],
    }


def force_reclassify(session: Session, progress=None) -> dict:
    from .classify import reclassify_all
    from .seed import seed_defaults
    from .taxonomy import load_channels, load_keywords, load_platform_map

    load_channels.cache_clear()
    load_platform_map.cache_clear()
    load_keywords.cache_clear()
    seed_defaults(session)
    session.flush()
    updated = reclassify_all(session, progress=progress)
    saved = save_applied_snapshot(session)
    return {
        "changed": True,
        "reclassified": updated,
        "fingerprint": saved["fingerprint"],
        "applied_at": saved["applied_at"],
    }
