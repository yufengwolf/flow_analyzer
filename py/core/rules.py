from __future__ import annotations

from sqlalchemy.orm import Session

from .models import CategoryKeyword, CategoryRule, FamilyAccount
from .catalog import (
    add_user_words,
    hide_user_word,
    save_user_catalog,
    split_keywords,
)
from .classify import reclassify_all
from .taxonomy import FIXED_PRIMARIES, FIXED_SUBCATEGORIES, VALID_PATHS


def list_rules(session: Session) -> list[dict]:
    """返回 7 个固定一级分类，每个带二级列表和关键词。"""
    # 按 path 收集关键词
    by_path: dict[str, list[dict]] = {}
    rows = (
        session.query(CategoryKeyword)
        .order_by(CategoryKeyword.category, CategoryKeyword.sort, CategoryKeyword.id)
        .all()
    )
    for row in rows:
        by_path.setdefault(row.category, []).append(
            {"id": row.id, "word": row.word, "origin": row.origin or "system"}
        )

    result: list[dict] = []
    for primary in FIXED_PRIMARIES:
        secondaries = []
        for sub in FIXED_SUBCATEGORIES.get(primary, []):
            path = f"{primary}/{sub}"
            secondaries.append(
                {
                    "name": sub,
                    "path": path,
                    "keywords": by_path.get(path, []),
                }
            )
        result.append(
            {
                "category": primary,
                "secondaries": secondaries,
                # 平路径关键词（无二级），目前只有「其他」（人情社交类）
                "flat_keywords": by_path.get(primary, []),
            }
        )
    return result


def _sync_joined(session: Session, path: str) -> None:
    """CategoryRule.keywords 字段保留兼容（按一级汇总）。"""
    primary = path.split("/", 1)[0] if "/" in path else path
    words = [
        row.word
        for row in session.query(CategoryKeyword)
        .filter(CategoryKeyword.category == path)
        .order_by(CategoryKeyword.sort, CategoryKeyword.id)
        .all()
    ]
    rule = session.query(CategoryRule).filter(CategoryRule.category == primary).first()
    if rule:
        existing = rule.keywords or ""
        existing_words = [w for w in existing.split("|") if w]
        for w in words:
            if w not in existing_words:
                existing_words.append(w)
        rule.keywords = "|".join(existing_words)


def add_category(session: Session, category: str) -> dict:
    """固定分类体系，禁止新增一级分类。"""
    raise ValueError("分类已固定为 7 个一级 + 对应二级，不能新增")


def delete_category(session: Session, category: str) -> int:
    """固定分类体系，禁止删除一级分类。"""
    raise ValueError("分类已固定为 7 个一级 + 对应二级，不能删除")


def add_keywords(session: Session, category: str, raw: str) -> dict:
    """往固定二级里加关键词。category 传「一级/二级」路径。"""
    path = category.strip()
    if path not in VALID_PATHS:
        raise ValueError(f"分类路径不合法，必须是固定的一级/二级组合，收到：{path}")
    words = split_keywords(raw, from_file=False)
    if not words:
        raise ValueError("关键词不能空")

    # 写用户配置（持久化）
    from .catalog import load_user_catalog

    catalog = load_user_catalog()
    add_user_words(catalog, path, words)
    save_user_catalog(catalog)

    existing = {
        row.word
        for row in session.query(CategoryKeyword)
        .filter(CategoryKeyword.category == path)
        .all()
    }
    last = (
        session.query(CategoryKeyword)
        .filter(CategoryKeyword.category == path)
        .order_by(CategoryKeyword.sort.desc())
        .first()
    )
    sort = last.sort if last else -1
    added: list[str] = []
    for word in words:
        if word in existing:
            continue
        sort += 1
        session.add(CategoryKeyword(category=path, word=word, sort=sort, origin="user"))
        existing.add(word)
        added.append(word)
    session.flush()
    _sync_joined(session, path)
    updated = reclassify_all(session)
    return {"category": path, "words": words, "added": added, "reclassified": updated}


def delete_keyword(session: Session, keyword_id: int) -> dict:
    row = session.get(CategoryKeyword, keyword_id)
    if row is None:
        raise KeyError(keyword_id)
    path = row.category
    system = (row.origin or "system") == "system"
    from .catalog import load_user_catalog

    catalog = load_user_catalog()
    hide_user_word(catalog, path, row.word, system=system)
    save_user_catalog(catalog)
    session.delete(row)
    session.flush()
    _sync_joined(session, path)
    return {"category": path, "reclassified": reclassify_all(session)}


def list_family(session: Session) -> list[dict]:
    rows = session.query(FamilyAccount).order_by(FamilyAccount.id).all()
    return [{"id": row.id, "name": row.name} for row in rows]


def add_family(session: Session, name: str) -> dict:
    row = FamilyAccount(name=name.strip())
    session.add(row)
    session.flush()
    return {"id": row.id, "name": row.name, "reclassified": reclassify_all(session)}


def delete_family(session: Session, account_id: int) -> dict:
    row = session.get(FamilyAccount, account_id)
    if row:
        session.delete(row)
        session.flush()
    return {"ok": True, "reclassified": reclassify_all(session)}
