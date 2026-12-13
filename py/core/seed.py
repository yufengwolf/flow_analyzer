from __future__ import annotations

import json
from pathlib import Path

from sqlalchemy.orm import Session

from .models import CategoryKeyword, CategoryRule, FamilyAccount, LedgerEntry
from .catalog import (
    CatalogFile,
    load_system_catalog,
    load_user_catalog,
    save_user_catalog,
)
from .taxonomy import (
    CATEGORY_RENAMES,
    FIXED_PRIMARIES,
    FIXED_SUBCATEGORIES,
    SEED,
    VALID_KEYWORD_PATHS,
    load_subcategories,
)


def _words_for(session: Session, path: str) -> list[CategoryKeyword]:
    return (
        session.query(CategoryKeyword)
        .filter(CategoryKeyword.category == path)
        .order_by(CategoryKeyword.sort, CategoryKeyword.id)
        .all()
    )


def _ensure_rule(session: Session, category: str, sort: int) -> CategoryRule:
    row = session.query(CategoryRule).filter(CategoryRule.category == category).first()
    if row is None:
        row = CategoryRule(category=category, keywords="", sort=sort, origin="system")
        session.add(row)
        session.flush()
        return row
    row.sort = sort
    return row


def _sync_joined(session: Session, path: str) -> None:
    primary = path.split("/", 1)[0] if "/" in path else path
    rule = session.query(CategoryRule).filter(CategoryRule.category == primary).first()
    if not rule:
        return
    all_words: list[str] = []
    for sub in FIXED_SUBCATEGORIES.get(primary, []):
        for row in _words_for(session, f"{primary}/{sub}"):
            if row.word not in all_words:
                all_words.append(row.word)
    rule.keywords = "|".join(all_words)


def _set_system_words(session: Session, path: str, words: list[str], hidden: set[str]) -> None:
    keep = [word for word in words if word not in hidden]
    existing = _words_for(session, path)
    by_word = {row.word: row for row in existing}
    for index, word in enumerate(keep):
        row = by_word.get(word)
        if row is None:
            session.add(CategoryKeyword(category=path, word=word, sort=index, origin="system"))
        else:
            row.sort = index
            if row.origin != "user":
                row.origin = "system"
    keep_set = set(keep)
    for row in existing:
        if row.origin == "system" and row.word not in keep_set:
            session.delete(row)
    session.flush()
    _sync_joined(session, path)


def _add_user_words(session: Session, path: str, words: list[str]) -> None:
    existing = {row.word for row in _words_for(session, path)}
    last = max((row.sort for row in _words_for(session, path)), default=-1)
    for word in words:
        if word in existing:
            continue
        last += 1
        session.add(CategoryKeyword(category=path, word=word, sort=last, origin="user"))
        existing.add(word)
    session.flush()
    _sync_joined(session, path)


def _migrate_user_catalog(user: CatalogFile) -> CatalogFile:
    """旧路径名不在固定集合里的丢弃（全新体系，旧分类名作废）。含「其他」平路径。"""
    clean = CatalogFile()
    for path in user.order:
        if path in VALID_KEYWORD_PATHS:
            if path not in clean.order:
                clean.order.append(path)
            clean.extras[path] = list(user.extras.get(path, []))
    for path, words in user.hidden_words.items():
        if path in VALID_KEYWORD_PATHS:
            clean.hidden_words[path] = list(words)
    clean.hidden_categories = [
        c for c in user.hidden_categories if c in FIXED_PRIMARIES
    ]
    return clean


def _system_paths() -> list[tuple[str, list[str]]]:
    """从 subcategories.txt 读系统关键词，返回 [(path, [words])]。空二级走平路径（其他）。"""
    subs = load_subcategories()
    result: list[tuple[str, list[str]]] = []
    for primary in FIXED_PRIMARIES:
        for sub, words in subs.get(primary, []):
            path = f"{primary}/{sub}" if sub else primary
            result.append((path, words))
    return result


def _salvage_into_user(session: Session, user: CatalogFile) -> CatalogFile:
    if user.order or user.hidden_words or user.hidden_categories:
        return user
    valid = VALID_KEYWORD_PATHS
    changed = False
    for row in session.query(CategoryKeyword).filter(CategoryKeyword.origin == "user").all():
        if row.category not in valid:
            continue
        if row.category not in user.order:
            user.order.append(row.category)
        extras = user.extras.setdefault(row.category, [])
        if row.word not in extras:
            extras.append(row.word)
            changed = True
    if changed:
        save_user_catalog(user)
    return user


_SPECIFIC_PATH_MOVES = {
    "资债杂项/娱乐休闲": "交通出行/娱乐休闲",
    "文教医疗/会员订阅": "生活缴费/会员订阅",
    "文教医疗/人情社交": "其他",
    "居住开销/其他居住": "生活缴费/其他生活缴费",
    "文教医疗/其他文教医疗": "教育医疗/其他教育医疗",
}


def _keyword_target_path(path: str) -> str:
    if path in _SPECIFIC_PATH_MOVES:
        return _SPECIFIC_PATH_MOVES[path]
    if path.startswith("居住开销/"):
        return "生活缴费/" + path.split("/", 1)[1]
    if path.startswith("文教医疗/"):
        return "教育医疗/" + path.split("/", 1)[1]
    return path


def _migrate_legacy_taxonomy(session: Session) -> None:
    """旧库迁移到 0.2.3 体系：一级改名 + 二级移动/合并。全新库无操作。"""
    # 1. 一级规则改名（新名已存在则丢弃旧规则）
    for old, new in CATEGORY_RENAMES.items():
        old_rule = session.query(CategoryRule).filter(CategoryRule.category == old).first()
        if not old_rule:
            continue
        new_rule = session.query(CategoryRule).filter(CategoryRule.category == new).first()
        if new_rule:
            session.delete(old_rule)
        else:
            old_rule.category = new
    session.flush()

    # 2. 关键词路径迁移（目标路径已含同词则丢弃本行，避免唯一约束冲突）
    keyword_rows = session.query(CategoryKeyword).all()
    existing = {(row.category, row.word) for row in keyword_rows}
    for row in keyword_rows:
        target = _keyword_target_path(row.category)
        if target == row.category:
            continue
        if (target, row.word) in existing:
            session.delete(row)
        else:
            existing.remove((row.category, row.word))
            row.category = target
            existing.add((target, row.word))
    session.flush()

    # 3. 流水迁移
    entries = session.query(LedgerEntry).all()
    for entry in entries:
        cat = entry.category
        sub = getattr(entry, "subcategory", "") or ""
        new_cat, new_sub = cat, sub
        if cat == "居住开销":
            new_cat = "生活缴费"
            if sub == "其他居住":
                new_sub = "其他生活缴费"
        elif cat == "文教医疗":
            if sub == "人情社交":
                new_cat, new_sub = "其他", ""
            elif sub == "会员订阅":
                new_cat, new_sub = "生活缴费", "会员订阅"
            else:
                new_cat = "教育医疗"
                if sub == "其他文教医疗":
                    new_sub = "其他教育医疗"
        elif cat == "资债杂项" and sub == "娱乐休闲":
            new_cat, new_sub = "交通出行", "娱乐休闲"
        if new_cat != cat or new_sub != sub:
            entry.category = new_cat
            entry.subcategory = new_sub
    session.flush()


def seed_defaults(session: Session) -> None:
    _migrate_legacy_taxonomy(session)

    # 7 个一级 CategoryRule
    for index, primary in enumerate(FIXED_PRIMARIES):
        _ensure_rule(session, primary, index)

    # 系统关键词：从 subcategories.txt 按 path 播种
    system_paths = _system_paths()
    user = _migrate_user_catalog(load_user_catalog())
    save_user_catalog(user)
    user = _salvage_into_user(session, user)
    hidden_words = user.hidden_words

    for path, words in system_paths:
        hidden = set(hidden_words.get(path, []))
        _set_system_words(session, path, words, hidden)
        extra = [word for word in user.extras.get(path, []) if word not in hidden]
        if extra:
            _add_user_words(session, path, extra)

    # 删除不在固定体系里的旧系统关键词
    valid_paths = VALID_KEYWORD_PATHS
    for row in session.query(CategoryKeyword).all():
        if row.origin == "system" and row.category not in valid_paths:
            session.delete(row)
    # 删除不在固定体系里的旧 CategoryRule
    for rule in session.query(CategoryRule).all():
        if rule.category not in FIXED_PRIMARIES:
            session.query(CategoryKeyword).filter(
                CategoryKeyword.category == rule.category
            ).delete(synchronize_session=False)
            session.delete(rule)

    session.flush()

    # 数据迁移：旧「资债杂项/其他资债」流水归入新一级「其他」（无二级）
    session.query(LedgerEntry).filter(
        LedgerEntry.category == "资债杂项",
        LedgerEntry.subcategory == "其他资债",
    ).update({LedgerEntry.category: "其他", LedgerEntry.subcategory: ""}, synchronize_session=False)

    if session.query(FamilyAccount).count() == 0:
        family_path = SEED / "family_accounts.json"
        if family_path.exists():
            data = json.loads(family_path.read_text(encoding="utf-8"))
            for name in data:
                if name and name.strip():
                    session.add(FamilyAccount(name=name.strip()))
