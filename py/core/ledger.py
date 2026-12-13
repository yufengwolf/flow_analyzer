from __future__ import annotations

import json
from datetime import datetime
from decimal import Decimal

from sqlalchemy import or_
from sqlalchemy.orm import Session

from .models import LedgerEntry


def list_entries(
    session: Session,
    q: str = "",
    source: str = "",
    category: str = "",
    owner: str = "",
    direction: str = "",
    start: datetime | None = None,
    end: datetime | None = None,
    include_ignore: bool = False,
    limit: int = 200,
    offset: int = 0,
) -> tuple[list[LedgerEntry], int]:
    query = session.query(LedgerEntry)
    query = _apply_filters(query, q, source, category, owner, direction, start, end, include_ignore)
    total = query.count()
    rows = (
        query.order_by(LedgerEntry.occurred_at.desc(), LedgerEntry.id.desc())
        .offset(offset)
        .limit(limit)
        .all()
    )
    return rows, total


def _apply_filters(query, q, source, category, owner, direction, start, end, include_ignore):
    if q:
        like = f"%{q}%"
        query = query.filter(
            or_(
                LedgerEntry.counterparty.like(like),
                LedgerEntry.description.like(like),
                LedgerEntry.category.like(like),
                LedgerEntry.subcategory.like(like),
            )
        )
    if source:
        query = query.filter(LedgerEntry.source == source)
    if category:
        query = query.filter(LedgerEntry.category == category)
    if owner:
        query = query.filter(LedgerEntry.owner == owner)
    if direction:
        query = query.filter(LedgerEntry.direction == direction)
    elif not include_ignore:
        query = query.filter(LedgerEntry.direction != "ignore")
    if start:
        query = query.filter(LedgerEntry.occurred_at >= start)
    if end:
        query = query.filter(LedgerEntry.occurred_at <= end)
    return query


def list_grouped_entries(
    session: Session,
    q: str = "",
    source: str = "",
    category: str = "",
    owner: str = "",
    direction: str = "",
    start: datetime | None = None,
    end: datetime | None = None,
    include_ignore: bool = False,
    limit: int = 50,
    offset: int = 0,
    sort: str = "time_desc",
) -> tuple[list[dict], int]:
    """按对方分组返回流水。每组含明细（时间从早到晚）、笔数、累计收支、最后交易时间。分页按对方数。

    sort: time_desc | time_asc | amount_desc | amount_asc
    """
    query = session.query(LedgerEntry)
    query = _apply_filters(query, q, source, category, owner, direction, start, end, include_ignore)
    rows = query.order_by(LedgerEntry.occurred_at.asc(), LedgerEntry.id.asc()).all()

    groups: dict[str, dict] = {}
    for row in rows:
        cp = row.counterparty or ""
        g = groups.get(cp)
        if g is None:
            g = {
                "counterparty": cp,
                "entries": [],
                "income": Decimal("0"),
                "expense": Decimal("0"),
                "transfer": Decimal("0"),
                "last_occurred_at": row.occurred_at,
                "last_source": row.source,
                "last_category": row.category,
                "last_raw_category": row.raw_category,
            }
            groups[cp] = g
        g["entries"].append(entry_to_dict(row))
        if row.direction == "income":
            g["income"] += row.amount
        elif row.direction == "expense":
            g["expense"] += row.amount
        elif row.direction == "transfer":
            g["transfer"] += row.amount
        if row.occurred_at >= g["last_occurred_at"]:
            g["last_occurred_at"] = row.occurred_at
            g["last_source"] = row.source
            g["last_category"] = row.category
            g["last_raw_category"] = row.raw_category

    if sort == "time_asc":
        group_list = sorted(groups.values(), key=lambda g: g["last_occurred_at"])
    elif sort == "amount_desc":
        group_list = sorted(groups.values(), key=lambda g: (g["income"] + g["expense"] + g["transfer"]), reverse=True)
    elif sort == "amount_asc":
        group_list = sorted(groups.values(), key=lambda g: (g["income"] + g["expense"] + g["transfer"]))
    else:
        group_list = sorted(groups.values(), key=lambda g: g["last_occurred_at"], reverse=True)
    total = len(group_list)
    page = group_list[offset : offset + limit]
    for g in page:
        g["count"] = len(g["entries"])
        g["income"] = f"{g['income']:.2f}"
        g["expense"] = f"{g['expense']:.2f}"
        g["transfer"] = f"{g['transfer']:.2f}"
        g["last_occurred_at"] = g["last_occurred_at"].isoformat(sep=" ")
    return page, total


def update_entry(session: Session, entry_id: int, category: str | None, direction: str | None) -> LedgerEntry:
    entry = session.get(LedgerEntry, entry_id)
    if entry is None:
        raise KeyError(entry_id)
    if category is not None:
        entry.category = category
        if category == "ignore":
            entry.direction = "ignore"
    if direction is not None:
        entry.direction = direction
        if direction == "ignore":
            entry.category = "ignore"
    session.flush()
    return entry


def entry_to_dict(entry: LedgerEntry) -> dict:
    try:
        raw = json.loads(entry.raw_json or "{}")
    except json.JSONDecodeError:
        raw = {}
    if not isinstance(raw, dict):
        raw = {}
    return {
        "id": entry.id,
        "occurred_at": entry.occurred_at.isoformat(sep=" "),
        "amount": f"{entry.amount:.2f}",
        "direction": entry.direction,
        "source": entry.source,
        "counterparty": entry.counterparty,
        "description": entry.description,
        "raw_category": entry.raw_category,
        "category": entry.category,
        "subcategory": getattr(entry, "subcategory", "") or "",
        "owner": getattr(entry, "owner", "") or "",
        "payment_method": entry.payment_method,
        "status": entry.status,
        "order_id": entry.order_id,
        "raw": raw,
    }


def list_owners(session: Session) -> list[str]:
    """从已有流水的 owner 字段收集所有非空值，去重排序。"""
    rows = session.query(LedgerEntry.owner).filter(LedgerEntry.owner != "").distinct().all()
    owners = sorted({(row[0] or "").strip() for row in rows if row and row[0]})
    return owners


def delete_entries(session: Session, ids: list[int]) -> dict:
    if not ids:
        return {"deleted": 0}
    count = (
        session.query(LedgerEntry)
        .filter(LedgerEntry.id.in_([int(i) for i in ids]))
        .delete(synchronize_session=False)
    )
    session.flush()
    return {"deleted": count}
