from __future__ import annotations

from sqlalchemy.orm import Session

from .models import ImportBatch, LedgerEntry
from .parsers.base import ParsedRow
from .parsers.detect import detect_and_parse
from .classify import classify_rows


def preview_file(session: Session, filename: str, payload: bytes, source_hint: str = "", owner: str = "") -> dict:
    parsed = detect_and_parse(filename, payload, source_hint=source_hint)
    rows = classify_rows(session, parsed.rows)
    existing = existing_fingerprints(session, [row.fingerprint() for row in rows])
    preview = []
    for row in rows:
        item = row.to_dict()
        item["duplicate"] = item["fingerprint"] in existing
        preview.append(item)
    preview.sort(key=lambda item: item.get("occurred_at") or "", reverse=True)
    return {
        "source": parsed.source,
        "label": parsed.label,
        "filename": filename,
        "owner": owner,
        "message": parsed.message,
        "columns": parsed.columns,
        "skipped_rows": parsed.skipped,
        "rows": preview,
        "stats": summarize(preview),
    }


def import_file(
    session: Session,
    filename: str,
    payload: bytes,
    source_hint: str = "",
    owner: str = "",
    progress=None,
) -> dict:
    parsed = detect_and_parse(filename, payload, source_hint=source_hint)
    if parsed.source is None:
        raise ValueError(parsed.message or "无法识别账单文件")
    rows = classify_rows(session, parsed.rows)
    fingerprints = [row.fingerprint() for row in rows]
    already = existing_fingerprints(session, fingerprints)
    batch = ImportBatch(
        filename=filename,
        source=parsed.source,
        owner=owner.strip(),
        row_count=len(rows),
        skipped=parsed.skipped,
    )
    session.add(batch)
    session.flush()
    inserted = 0
    skipped_dupes = 0
    total = len(rows)
    if progress and total:
        progress(0, total)
    for index, row in enumerate(rows, start=1):
        if row.fingerprint() in already:
            skipped_dupes += 1
        else:
            session.add(
                LedgerEntry(
                    occurred_at=row.occurred_at,
                    amount=row.amount,
                    direction=row.direction,
                    source=row.source,
                    counterparty=row.counterparty,
                    description=row.description,
                    raw_category=row.raw_category,
                    category=row.category,
                    subcategory=row.subcategory or "",
                    payment_method=row.payment_method,
                    status=row.status,
                    order_id=row.order_id,
                    owner=owner.strip(),
                    fingerprint=row.fingerprint(),
                    import_batch_id=batch.id,
                    raw_json=row.raw_json(),
                )
            )
            already.add(row.fingerprint())
            inserted += 1
        if progress and (index == total or index % 20 == 0):
            progress(index, total)
    batch.inserted = inserted
    batch.skipped = parsed.skipped + skipped_dupes
    session.flush()
    return {
        "batch_id": batch.id,
        "source": parsed.source,
        "label": parsed.label,
        "filename": filename,
        "owner": owner.strip(),
        "inserted": inserted,
        "duplicates": skipped_dupes,
        "skipped_rows": parsed.skipped,
        "total": total,
    }


def existing_fingerprints(session: Session, fingerprints: list[str]) -> set[str]:
    if not fingerprints:
        return set()
    rows = (
        session.query(LedgerEntry.fingerprint)
        .filter(LedgerEntry.fingerprint.in_(fingerprints))
        .all()
    )
    return {row[0] for row in rows}


def summarize(rows: list[dict]) -> dict:
    stats = {"expense": 0.0, "income": 0.0, "ignore": 0, "duplicate": 0, "count": len(rows)}
    for row in rows:
        if row.get("duplicate"):
            stats["duplicate"] += 1
        if row["direction"] == "expense":
            stats["expense"] += float(row["amount"])
        elif row["direction"] == "income":
            stats["income"] += float(row["amount"])
        elif row["direction"] == "ignore":
            stats["ignore"] += 1
    stats["expense"] = round(stats["expense"], 2)
    stats["income"] = round(stats["income"], 2)
    return stats
