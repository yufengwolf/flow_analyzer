from __future__ import annotations

import json
from decimal import Decimal

from sqlalchemy.orm import Session

from .models import Category, CategoryKeyword, FamilyAccount, LedgerEntry, Subcategory
from .parsers.base import ParsedRow, cross_platform_duplicate, map_direction, should_ignore
from .taxonomy import (
    RESERVED_SECONDARY,
    infer_channel_default,
    keyword_text,
    map_platform_category,
    pick_taxonomy,
)


def load_categories(session: Session) -> set[str]:
    return {row.name for row in session.query(Category).all()}


def load_taxonomy(session: Session) -> list[tuple[str, list[tuple[str, str]]]]:
    """从 DB 读全部关键词，按 一级/二级 路径分组：[(path, [(word, origin)])]。"""
    rows = (
        session.query(CategoryKeyword)
        .order_by(CategoryKeyword.category, CategoryKeyword.sort, CategoryKeyword.id)
        .all()
    )
    grouped: dict[str, list[tuple[str, str]]] = {}
    for row in rows:
        grouped.setdefault(row.category, []).append((row.word, row.origin or "system"))

    # 固定顺序：按用户维护的一级 / 二级顺序，未覆盖路径排最后
    primaries = [row.name for row in session.query(Category).order_by(Category.sort, Category.id).all()]
    subs: dict[str, list[str]] = {}
    for row in session.query(Subcategory).order_by(Subcategory.sort, Subcategory.id).all():
        subs.setdefault(row.primary_name, []).append(row.name)

    order: list[str] = []
    for primary in primaries:
        paths = [f"{primary}/{RESERVED_SECONDARY}"] + [f"{primary}/{name}" for name in subs.get(primary, [])]
        for path in paths:
            if path in grouped:
                order.append(path)
        for path in grouped:
            if path.startswith(primary + "/") and path not in order:
                order.append(path)
    for path in grouped:
        if path not in order:
            order.append(path)
    return [(path, grouped[path]) for path in order]


def family_names(session: Session) -> set[str]:
    return {row.name for row in session.query(FamilyAccount).all()}


def classify_row(
    row: ParsedRow,
    taxonomy: list[tuple[str, list[tuple[str, str]]]],
    family: set[str],
    categories: set[str],
    *,
    channels: set[str] | None = None,
) -> ParsedRow:
    if row.direction == "ignore":
        row.category = "ignore"
        row.subcategory = ""
        return row
    if row.counterparty in family:
        row.direction = "ignore"
        row.category = "ignore"
        row.subcategory = ""
        return row
    if cross_platform_duplicate(row.source, row.description) or cross_platform_duplicate(
        row.source, row.text_blob
    ):
        row.direction = "ignore"
        row.category = "ignore"
        row.subcategory = ""
        return row
    # 转账（资金划拨，非消费）：按平台原分类「转账」识别，单独标方向
    if row.direction == "expense" and row.raw_category == "转账":
        row.direction = "transfer"
    note = ""
    if isinstance(row.raw, dict):
        note = str(row.raw.get("备注") or "")
    text = keyword_text(row.counterparty, row.description, note)
    mapped = map_platform_category(row.source, row.raw_category)
    primary, secondary = pick_taxonomy(
        text,
        taxonomy,
        categories,
        mapped_primary=mapped,
        channel_default=infer_channel_default(text),
    )
    row.category = primary
    row.subcategory = secondary
    return row


def classify_rows(session: Session, rows: list[ParsedRow]) -> list[ParsedRow]:
    taxonomy = load_taxonomy(session)
    family = family_names(session)
    categories = load_categories(session)
    return [classify_row(row, taxonomy, family, categories) for row in rows]


def _parsed_from_entry(entry: LedgerEntry) -> ParsedRow:
    try:
        raw = json.loads(entry.raw_json or "{}")
    except json.JSONDecodeError:
        raw = {}
    if not isinstance(raw, dict):
        raw = {}
    direction = map_direction(raw.get("收/支") or "")
    if direction == "unknown":
        direction = entry.direction if entry.direction not in {"ignore", "transfer"} else "expense"
    status = str(raw.get("交易状态") or raw.get("当前状态") or entry.status or "")
    amount = Decimal(entry.amount)
    if should_ignore(status, direction, amount):
        direction = "ignore"
    return ParsedRow(
        occurred_at=entry.occurred_at,
        amount=amount,
        direction=direction,
        source=entry.source,
        counterparty=entry.counterparty,
        description=entry.description,
        raw_category=entry.raw_category,
        payment_method=entry.payment_method,
        status=status,
        order_id=entry.order_id,
        raw={str(key): str(value) for key, value in raw.items()},
    )


def reclassify_all(session: Session, progress=None) -> int:
    taxonomy = load_taxonomy(session)
    family = family_names(session)
    categories = load_categories(session)
    updated = 0
    entries = session.query(LedgerEntry).all()
    total = len(entries)
    for index, entry in enumerate(entries, 1):
        parsed = classify_row(_parsed_from_entry(entry), taxonomy, family, categories)
        if (
            entry.category != parsed.category
            or entry.direction != parsed.direction
            or (getattr(entry, "subcategory", "") or "") != (parsed.subcategory or "")
        ):
            entry.category = parsed.category
            entry.direction = parsed.direction
            entry.subcategory = parsed.subcategory or ""
            updated += 1
        if progress is not None and (index % 20 == 0 or index == total):
            progress(index, total)
    session.flush()
    from .snapshot import save_applied_snapshot

    save_applied_snapshot(session)
    return updated
