from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from pathlib import Path

from .database import db_path, resolve_data_path

# 系统分类单源（monorepo 根 seeds/categories.json）
SYSTEM_CATALOG = Path(__file__).resolve().parent.parent.parent / "seeds" / "categories.json"
REGEX_MARKS = "^$()[]"


def user_catalog_path() -> Path:
    raw = os.environ.get("FLOW_USER_RULES_PATH")
    if raw:
        path = resolve_data_path(raw)
    else:
        path = db_path().parent / "user-categories.txt"
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def split_keywords(raw: str, *, from_file: bool = False) -> list[str]:
    parts = (raw or "").split("|") if from_file else re.split(r"[|\s]+", raw or "")
    words: list[str] = []
    for part in parts:
        part = part.strip()
        if not part:
            continue
        if from_file and any(mark in part for mark in REGEX_MARKS):
            found = re.findall(r"[\u4e00-\u9fffA-Za-z0-9]+", part)
            if not found:
                continue
            part = found[0]
        elif not from_file:
            part = part.strip()
        if part and part not in words:
            words.append(part)
    return words


@dataclass
class CatalogFile:
    extras: dict[str, list[str]] = field(default_factory=dict)
    hidden_words: dict[str, list[str]] = field(default_factory=dict)
    hidden_categories: list[str] = field(default_factory=list)
    order: list[str] = field(default_factory=list)


def parse_catalog(text: str, *, from_file: bool = True) -> CatalogFile:
    catalog = CatalogFile()
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        hidden = line.startswith("-")
        if hidden:
            line = line[1:].strip()
        if ":" not in line:
            continue
        category, keywords = line.split(":", 1)
        category = category.strip()
        if not category:
            continue
        words = split_keywords(keywords, from_file=from_file)
        if hidden:
            if keywords.strip() == "*":
                if category not in catalog.hidden_categories:
                    catalog.hidden_categories.append(category)
            elif words:
                current = catalog.hidden_words.setdefault(category, [])
                for word in words:
                    if word not in current:
                        current.append(word)
            continue
        if category not in catalog.order:
            catalog.order.append(category)
        current = catalog.extras.setdefault(category, [])
        for word in words:
            if word not in current:
                current.append(word)
    return catalog


def load_system_catalog() -> CatalogFile:
    if not SYSTEM_CATALOG.exists():
        return CatalogFile()
    return parse_catalog(SYSTEM_CATALOG.read_text(encoding="utf-8"), from_file=True)


def load_user_catalog() -> CatalogFile:
    path = user_catalog_path()
    if not path.exists():
        return CatalogFile()
    return parse_catalog(path.read_text(encoding="utf-8"), from_file=True)


def dump_catalog(catalog: CatalogFile) -> str:
    lines = [
        "# 用户关键词配置。系统默认在 app/seed/subcategories.txt",
        "# 加关键词到固定二级：衣食消费/餐饮外卖:喜茶|瑞幸",
        "# 隐藏系统关键词：-衣食消费/餐饮外卖:外卖",
        "",
    ]
    for category in catalog.order:
        words = catalog.extras.get(category, [])
        joined = "|".join(words)
        lines.append(f"{category}:{joined}" if joined else f"{category}:")
    for category, words in catalog.hidden_words.items():
        if category in catalog.hidden_categories or not words:
            continue
        lines.append(f"-{category}:{'|'.join(words)}")
    for category in catalog.hidden_categories:
        lines.append(f"-{category}:*")
    return "\n".join(lines).rstrip() + "\n"


def save_user_catalog(catalog: CatalogFile) -> None:
    path = user_catalog_path()
    has_content = catalog.order or catalog.hidden_words or catalog.hidden_categories
    if not has_content:
        if path.exists():
            path.write_text(
                "# 用户分类配置。系统默认在 app/seed/categories.txt\n",
                encoding="utf-8",
            )
        return
    path.write_text(dump_catalog(catalog), encoding="utf-8")


def add_user_words(catalog: CatalogFile, category: str, words: list[str]) -> None:
    if category not in catalog.order:
        catalog.order.append(category)
    extra = catalog.extras.setdefault(category, [])
    hidden = catalog.hidden_words.setdefault(category, [])
    for word in words:
        if word in hidden:
            hidden.remove(word)
        if word not in extra:
            extra.append(word)
    if category in catalog.hidden_categories:
        catalog.hidden_categories.remove(category)


def hide_user_word(catalog: CatalogFile, category: str, word: str, *, system: bool) -> None:
    extra = catalog.extras.get(category, [])
    if word in extra:
        extra.remove(word)
    if system:
        hidden = catalog.hidden_words.setdefault(category, [])
        if word not in hidden:
            hidden.append(word)


def hide_user_category(catalog: CatalogFile, category: str, *, system: bool) -> None:
    if category in catalog.order:
        catalog.order.remove(category)
    catalog.extras.pop(category, None)
    catalog.hidden_words.pop(category, None)
    if system and category not in catalog.hidden_categories:
        catalog.hidden_categories.append(category)
