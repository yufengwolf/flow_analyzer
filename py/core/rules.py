from __future__ import annotations

from sqlalchemy import or_
from sqlalchemy.orm import Session

from .models import Category, CategoryKeyword, FamilyAccount, LedgerEntry, Subcategory
from .classify import reclassify_all
from .taxonomy import RESERVED_SECONDARY, UNCATEGORIZED

# ===== 分类 / 二级分类的增删改（级联更新关键词与历史流水）=====


def _get_category(session: Session, name: str) -> Category:
    row = session.query(Category).filter(Category.name == name).first()
    if row is None:
        raise KeyError(name)
    return row


def _get_subcategory(session: Session, primary: str, name: str) -> Subcategory:
    row = (
        session.query(Subcategory)
        .filter(Subcategory.primary_name == primary, Subcategory.name == name)
        .first()
    )
    if row is None:
        raise KeyError(f"{primary}/{name}")
    return row


def list_rules(session: Session) -> list[dict]:
    """返回全部一级分类，每个带二级列表和关键词（含隐式「未分类」桶）。"""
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

    subs_by_primary: dict[str, list[str]] = {}
    for row in session.query(Subcategory).order_by(Subcategory.sort, Subcategory.id).all():
        subs_by_primary.setdefault(row.primary_name, []).append(row.name)

    result: list[dict] = []
    for category in session.query(Category).order_by(Category.sort, Category.id).all():
        paths = [RESERVED_SECONDARY] + subs_by_primary.get(category.name, [])
        secondaries = [
            {
                "name": name,
                "path": f"{category.name}/{name}",
                "keywords": by_path.get(f"{category.name}/{name}", []),
            }
            for name in paths
        ]
        result.append(
            {
                "category": category.name,
                "secondaries": secondaries,
                # 保留字段：旧版「其他」平路径关键词
                "flat_keywords": by_path.get(category.name, []),
            }
        )
    return result


def add_category(session: Session, name: str) -> dict:
    name = (name or "").strip()
    if not name:
        raise ValueError("分类名不能为空")
    if session.query(Category).filter(Category.name == name).first():
        raise ValueError(f"分类已存在：{name}")
    last = session.query(Category).order_by(Category.sort.desc()).first()
    sort = (last.sort + 1) if last else 0
    session.add(Category(name=name, sort=sort, origin="user"))
    session.flush()
    return {"category": name}


def rename_category(session: Session, old_name: str, new_name: str) -> dict:
    new_name = (new_name or "").strip()
    if not new_name:
        raise ValueError("分类名不能为空")
    row = _get_category(session, old_name)
    if new_name != old_name and session.query(Category).filter(Category.name == new_name).first():
        raise ValueError(f"分类已存在：{new_name}")
    row.name = new_name
    # 二级分类
    for sub in session.query(Subcategory).filter(Subcategory.primary_name == old_name).all():
        sub.primary_name = new_name
    # 关键词路径
    for keyword in (
        session.query(CategoryKeyword)
        .filter(
            or_(
                CategoryKeyword.category == old_name,
                CategoryKeyword.category.like(f"{old_name}/%"),
            )
        )
        .all()
    ):
        keyword.category = new_name + keyword.category[len(old_name):]
    # 历史流水
    session.query(LedgerEntry).filter(LedgerEntry.category == old_name).update(
        {LedgerEntry.category: new_name}, synchronize_session=False
    )
    session.flush()
    return {"category": new_name}


def delete_category(session: Session, name: str) -> dict:
    row = _get_category(session, name)
    session.query(CategoryKeyword).filter(
        or_(
            CategoryKeyword.category == name,
            CategoryKeyword.category.like(f"{name}/%"),
        )
    ).delete(synchronize_session=False)
    session.query(Subcategory).filter(Subcategory.primary_name == name).delete(
        synchronize_session=False
    )
    session.query(LedgerEntry).filter(LedgerEntry.category == name).update(
        {LedgerEntry.category: UNCATEGORIZED, LedgerEntry.subcategory: ""},
        synchronize_session=False,
    )
    session.delete(row)
    session.flush()
    return {"deleted": name}


def add_subcategory(session: Session, primary: str, name: str) -> dict:
    name = (name or "").strip()
    if not name or name == RESERVED_SECONDARY:
        raise ValueError(f"二级分类名不能为空，也不能是保留字「{RESERVED_SECONDARY}」")
    _get_category(session, primary)
    if (
        session.query(Subcategory)
        .filter(Subcategory.primary_name == primary, Subcategory.name == name)
        .first()
    ):
        raise ValueError(f"二级分类已存在：{primary}/{name}")
    last = (
        session.query(Subcategory)
        .filter(Subcategory.primary_name == primary)
        .order_by(Subcategory.sort.desc())
        .first()
    )
    sort = (last.sort + 1) if last else 0
    session.add(Subcategory(primary_name=primary, name=name, sort=sort, origin="user"))
    session.flush()
    return {"primary": primary, "name": name}


def rename_subcategory(session: Session, primary: str, old_name: str, new_name: str) -> dict:
    new_name = (new_name or "").strip()
    if not new_name or new_name == RESERVED_SECONDARY:
        raise ValueError(f"二级分类名不能为空，也不能是保留字「{RESERVED_SECONDARY}」")
    row = _get_subcategory(session, primary, old_name)
    if new_name != old_name and (
        session.query(Subcategory)
        .filter(Subcategory.primary_name == primary, Subcategory.name == new_name)
        .first()
    ):
        raise ValueError(f"二级分类已存在：{primary}/{new_name}")
    row.name = new_name
    session.query(CategoryKeyword).filter(
        CategoryKeyword.category == f"{primary}/{old_name}"
    ).update(
        {CategoryKeyword.category: f"{primary}/{new_name}"}, synchronize_session=False
    )
    session.query(LedgerEntry).filter(
        LedgerEntry.category == primary, LedgerEntry.subcategory == old_name
    ).update({LedgerEntry.subcategory: new_name}, synchronize_session=False)
    session.flush()
    return {"primary": primary, "name": new_name}


def delete_subcategory(session: Session, primary: str, name: str) -> dict:
    row = _get_subcategory(session, primary, name)
    session.query(CategoryKeyword).filter(
        CategoryKeyword.category == f"{primary}/{name}"
    ).delete(synchronize_session=False)
    session.query(LedgerEntry).filter(
        LedgerEntry.category == primary, LedgerEntry.subcategory == name
    ).update({LedgerEntry.subcategory: RESERVED_SECONDARY}, synchronize_session=False)
    session.delete(row)
    session.flush()
    return {"deleted": f"{primary}/{name}"}


# ===== 关键词 =====


def _validate_keyword_path(session: Session, path: str) -> str:
    if not path:
        raise ValueError("分类不能为空")
    primary = path.split("/", 1)[0]
    secondary = path.split("/", 1)[1] if "/" in path else RESERVED_SECONDARY
    if not secondary:
        secondary = RESERVED_SECONDARY
    _get_category(session, primary)
    if secondary != RESERVED_SECONDARY:
        exists = (
            session.query(Subcategory)
            .filter(Subcategory.primary_name == primary, Subcategory.name == secondary)
            .first()
        )
        if exists is None:
            # 允许直接给新二级路径加词：自动补建二级分类
            last = (
                session.query(Subcategory)
                .filter(Subcategory.primary_name == primary)
                .order_by(Subcategory.sort.desc())
                .first()
            )
            session.add(
                Subcategory(
                    primary_name=primary,
                    name=secondary,
                    sort=(last.sort + 1) if last else 0,
                    origin="user",
                )
            )
            session.flush()
    return f"{primary}/{secondary}"


def add_keywords(session: Session, category: str, raw: str) -> dict:
    """往「一级/二级」路径里加关键词。二级为空时落到「未分类」桶。"""
    path = _validate_keyword_path(session, (category or "").strip())
    words: list[str] = []
    for part in (raw or "").replace("|", " ").split():
        word = part.strip()
        if word and word not in words:
            words.append(word)
    if not words:
        raise ValueError("关键词不能空")

    existing = {
        row.word
        for row in session.query(CategoryKeyword).filter(CategoryKeyword.category == path).all()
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
    updated = reclassify_all(session)
    return {"category": path, "words": words, "added": added, "reclassified": updated}


def delete_keyword(session: Session, keyword_id: int) -> dict:
    row = session.get(CategoryKeyword, keyword_id)
    if row is None:
        raise KeyError(keyword_id)
    path = row.category
    session.delete(row)
    session.flush()
    return {"category": path, "reclassified": reclassify_all(session)}


# ===== 家庭账户 =====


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
