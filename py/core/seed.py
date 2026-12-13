from __future__ import annotations

import json
from datetime import datetime

from sqlalchemy.orm import Session

from .models import AppMeta, Category, CategoryKeyword, FamilyAccount, Subcategory
from .taxonomy import RESERVED_SECONDARY, SEED, load_keywords


def _meta(session: Session) -> dict[str, str]:
    return {row.key: row.value for row in session.query(AppMeta).all()}


def _set_meta(session: Session, key: str, value: str) -> None:
    row = session.get(AppMeta, key)
    if row is None:
        session.add(AppMeta(key=key, value=value))
    else:
        row.value = value


def _seed_categories(session: Session) -> None:
    """一级分类：只在一级分类表为空时播种，来源是 keywords.json 的键（顺序即显示顺序）。"""
    if session.query(Category).count() > 0:
        return
    for index, name in enumerate(load_keywords().keys()):
        session.add(Category(name=name, sort=index, origin="system"))
    session.flush()


def _dedupe_system_keywords(session: Session) -> None:
    seen: set[tuple[str, str]] = set()
    rows = (
        session.query(CategoryKeyword)
        .filter(CategoryKeyword.origin == "system")
        .order_by(CategoryKeyword.id)
        .all()
    )
    for row in rows:
        key = (row.category, row.word)
        if key in seen:
            session.delete(row)
        else:
            seen.add(key)
    session.flush()


def _migrate_keyword_paths(session: Session) -> None:
    """旧库一次性迁移：历史关键词路径统一到「一级/未分类」。"""
    rows = session.query(CategoryKeyword).all()
    existing = {(row.category, row.word): row for row in rows}
    for row in rows:
        primary = row.category.split("/", 1)[0] if "/" in row.category else row.category
        target = f"{primary}/{RESERVED_SECONDARY}"
        if target == row.category:
            continue
        clash = existing.get((target, row.word))
        existing.pop((row.category, row.word), None)
        if clash is not None:
            session.delete(row)
        else:
            row.category = target
            existing[(target, row.word)] = row
    session.flush()


def _ensure_subcategory(session: Session, primary: str, name: str, origin: str = "system") -> None:
    """确保二级分类存在（「未分类」为隐式桶，不入表）。"""
    if not name or name == RESERVED_SECONDARY:
        return
    exists = (
        session.query(Subcategory)
        .filter(Subcategory.primary_name == primary, Subcategory.name == name)
        .first()
    )
    if exists is not None:
        return
    last = (
        session.query(Subcategory)
        .filter(Subcategory.primary_name == primary)
        .order_by(Subcategory.sort.desc())
        .first()
    )
    session.add(
        Subcategory(
            primary_name=primary,
            name=name,
            sort=(last.sort + 1) if last else 0,
            origin=origin,
        )
    )
    session.flush()


def _seed_system_keywords(session: Session) -> None:
    """把 seeds/keywords.json 播种到「一级/二级」，默认二级为「未分类」。"""
    names = {row.name for row in session.query(Category).all()}
    seen: set[tuple[str, str]] = set()
    sort = 0
    for primary, secondaries in load_keywords().items():
        if primary not in names:
            continue
        for secondary, words in secondaries.items():
            sub = secondary or RESERVED_SECONDARY
            _ensure_subcategory(session, primary, sub)
            path = f"{primary}/{sub}"
            for word in words:
                if not word or (path, word) in seen:
                    continue
                seen.add((path, word))
                sort += 1
                session.add(
                    CategoryKeyword(category=path, word=word, sort=sort, origin="system")
                )
    session.flush()


def _sync_subcategories_from_keywords(session: Session) -> None:
    """关键词里的「一级/二级」路径同步进 subcategories 表（只同步现存一级）。幂等。"""
    valid = {row.name for row in session.query(Category).all()}
    for row in session.query(CategoryKeyword).all():
        if "/" not in row.category:
            continue
        primary, secondary = row.category.split("/", 1)
        if primary in valid:
            _ensure_subcategory(session, primary, secondary, origin="user")


def _drop_orphan_system_keywords(session: Session) -> None:
    """清掉一级已不存在（被删除 / 被 seeds 改名）的系统关键词。"""
    valid = {row.name for row in session.query(Category).all()}
    for row in session.query(CategoryKeyword).filter(CategoryKeyword.origin == "system").all():
        primary = row.category.split("/", 1)[0]
        if primary not in valid:
            session.delete(row)
    session.flush()


def seed_defaults(session: Session) -> None:
    meta = _meta(session)
    first_run = "seeded_at" not in meta
    # 一级分类表为空 = 全新库，或从旧版升级（旧版没有 categories 表）
    fresh_taxonomy = session.query(Category).count() == 0

    _seed_categories(session)

    if fresh_taxonomy:
        # 系统关键词完全按 seeds 重建（旧体系作废）
        session.query(CategoryKeyword).filter(CategoryKeyword.origin == "system").delete(
            synchronize_session=False
        )
        _seed_system_keywords(session)
        _set_meta(
            session,
            "keyword_paths_migrated",
            datetime.now().isoformat(sep=" ", timespec="seconds"),
        )
    else:
        _dedupe_system_keywords(session)
        # 旧库一次性迁移：之后不再改写，避免冲掉自定义二级
        if "keyword_paths_migrated" not in meta:
            _migrate_keyword_paths(session)
            _set_meta(
                session,
                "keyword_paths_migrated",
                datetime.now().isoformat(sep=" ", timespec="seconds"),
            )
        _drop_orphan_system_keywords(session)

    _sync_subcategories_from_keywords(session)

    if session.query(FamilyAccount).count() == 0:
        family_path = SEED / "family_accounts.json"
        if family_path.exists():
            data = json.loads(family_path.read_text(encoding="utf-8"))
            for name in data:
                if name and name.strip():
                    session.add(FamilyAccount(name=name.strip()))

    if first_run:
        _set_meta(session, "seeded_at", datetime.now().isoformat(sep=" ", timespec="seconds"))
    session.flush()


def rebuild_from_seeds(session: Session) -> dict:
    """清空一级 / 二级 / 全部关键词，按 seeds/keywords.json 重建，并重算历史流水。"""
    session.query(CategoryKeyword).delete(synchronize_session=False)
    session.query(Subcategory).delete(synchronize_session=False)
    session.query(Category).delete(synchronize_session=False)
    session.flush()

    _seed_categories(session)
    _seed_system_keywords(session)
    _sync_subcategories_from_keywords(session)

    now = datetime.now().isoformat(sep=" ", timespec="seconds")
    for key in ("categories_seeded", "seeded_at", "keyword_paths_migrated"):
        _set_meta(session, key, now)
    session.flush()

    from .classify import reclassify_all

    updated = reclassify_all(session)
    names = [
        row.name for row in session.query(Category).order_by(Category.sort, Category.id).all()
    ]
    return {"categories": names, "reclassified": updated}
