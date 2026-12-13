from __future__ import annotations

from collections import defaultdict
from datetime import datetime
from decimal import Decimal

from sqlalchemy.orm import Session

from .models import LedgerEntry
from .settings import load_settings
from .taxonomy import UNCATEGORIZED

GRAINS = {"week", "month", "year"}


def _bucket(occurred_at: datetime, grain: str) -> str:
    if grain == "year":
        return occurred_at.strftime("%Y")
    if grain == "week":
        iso_year, iso_week, _ = occurred_at.isocalendar()
        return f"{iso_year}-W{iso_week:02d}"
    return occurred_at.strftime("%Y-%m")


def _build_for_rows(rows: list[LedgerEntry], grain: str, kind: str, use_sub: bool) -> dict:
    """给一批 LedgerEntry 生成报表数据。"""
    by_period: dict[str, Decimal] = defaultdict(lambda: Decimal("0"))
    by_category: dict[str, Decimal] = defaultdict(lambda: Decimal("0"))
    by_subcategory: dict[str, dict[str, Decimal]] = defaultdict(
        lambda: defaultdict(lambda: Decimal("0"))
    )
    by_source: dict[str, Decimal] = defaultdict(lambda: Decimal("0"))
    total = Decimal("0")
    for row in rows:
        amount = Decimal(row.amount)
        total += amount
        by_period[_bucket(row.occurred_at, grain)] += amount
        primary = row.category or UNCATEGORIZED
        by_category[primary] += amount
        sub = getattr(row, "subcategory", "") or ""
        if sub:
            by_subcategory[primary][sub] += amount
        by_source[row.source] += amount

    def as_items(mapping: dict[str, Decimal], sort_by_key: bool = False) -> list[dict]:
        items = [{"key": key, "amount": f"{value:.2f}"} for key, value in mapping.items()]
        if sort_by_key:
            items.sort(key=lambda item: item["key"])
        else:
            items.sort(key=lambda item: Decimal(item["amount"]), reverse=True)
        return items

    category_tree: list[dict] = []
    for item in as_items(by_category):
        primary = item["key"]
        children = as_items(by_subcategory.get(primary, {}))
        category_tree.append(
            {
                "key": primary,
                "amount": item["amount"],
                "children": children,
            }
        )

    categories: list[dict]
    if use_sub:
        flat: dict[str, Decimal] = {}
        for primary, value in by_category.items():
            children = by_subcategory.get(primary) or {}
            if children:
                for sub, sub_value in children.items():
                    flat[f"{primary}/{sub}"] = sub_value
            else:
                flat[primary] = value
        categories = as_items(flat)
    else:
        categories = as_items(by_category)

    return {
        "total": f"{total:.2f}",
        "count": len(rows),
        "periods": as_items(by_period, sort_by_key=True),
        "categories": categories,
        "category_tree": category_tree,
        "sources": as_items(by_source),
    }


def build_report(
    session: Session,
    grain: str = "month",
    kind: str = "expense",
    owner: str = "",
    start: datetime | None = None,
    end: datetime | None = None,
) -> dict:
    if grain not in GRAINS:
        grain = "month"
    if kind not in {"expense", "income"}:
        kind = "expense"
    query = session.query(LedgerEntry).filter(LedgerEntry.direction == kind)
    if owner:
        query = query.filter(LedgerEntry.owner == owner)
    if start:
        query = query.filter(LedgerEntry.occurred_at >= start)
    if end:
        query = query.filter(LedgerEntry.occurred_at <= end)
    rows = query.all()

    use_sub = load_settings().get("use_subcategory")
    base = _build_for_rows(rows, grain, kind, use_sub)
    result = {"grain": grain, "kind": kind, "owner": owner, **base}

    # 未指定 owner 时，额外返回按 owner 拆分的对比数据
    if not owner:
        by_owner: dict[str, list[LedgerEntry]] = defaultdict(list)
        for row in rows:
            by_owner[row.owner or "(未归属)"].append(row)
        result["by_owner"] = [
            {"owner": name, **_build_for_rows(owner_rows, grain, kind, use_sub)}
            for name, owner_rows in sorted(by_owner.items())
        ]

    return result
