from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation
import hashlib
import json
import re
from typing import Any


AMOUNT_RE = re.compile(
    r"(-?\d+(?:\.\d+)?)(?:\s*\(已退款\s*(\d+(?:\.\d+)?)\))?",
)
DATETIME_RE = re.compile(r"(\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}:\d{2})?)")
CROSS_PLATFORM_RE = re.compile(
    r"京东[-－]?订单编号|美团订单|抖音(支付|订单)|拼多多订单",
)


def clean_cell(value: Any) -> str:
    text = "" if value is None else str(value)
    return text.replace("\t", "").replace("*", "").replace("\ufeff", "").strip()


def parse_amount(value: Any) -> Decimal:
    text = clean_cell(value).replace("¥", "").replace("￥", "").replace(",", "").replace(" ", "")
    if not text:
        return Decimal("0")
    match = AMOUNT_RE.search(text)
    if not match:
        return Decimal("0")
    try:
        amount = Decimal(match.group(1))
    except InvalidOperation:
        return Decimal("0")
    if match.group(2):
        try:
            amount -= Decimal(match.group(2))
        except InvalidOperation:
            pass
    return amount


def parse_datetime(value: Any) -> datetime | None:
    text = clean_cell(value)
    match = DATETIME_RE.search(text)
    if not match:
        return None
    raw = match.group(1).replace("T", " ")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(raw, fmt)
        except ValueError:
            continue
    return None


def map_direction(value: Any) -> str:
    text = clean_cell(value)
    if text in {"支出"}:
        return "expense"
    if text in {"收入"}:
        return "income"
    if text in {"不计收支", "/", "转账"}:
        return "transfer"
    return "unknown"


def refund_in_status(status: str, amount: Decimal) -> Decimal:
    match = re.search(r"(?:已退款|退款)[^\d]*(\d+(?:\.\d+)?)", status)
    if not match:
        return amount
    refund = Decimal(match.group(1))
    return amount - refund if refund <= amount else Decimal("0")


def should_ignore(status: str, direction: str, amount: Decimal) -> bool:
    if amount == 0:
        return True
    if direction in {"transfer", "unknown"}:
        return True
    return bool(re.search(r"交易关闭|对方已退还|已全额退款|已关闭", status))


def cross_platform_duplicate(source: str, description: str) -> bool:
    if source in {"jd", "meituan", "douyin"}:
        return False
    return bool(CROSS_PLATFORM_RE.search(description))


@dataclass(slots=True)
class ParsedRow:
    occurred_at: datetime
    amount: Decimal
    direction: str
    source: str
    counterparty: str
    description: str
    raw_category: str
    payment_method: str
    status: str
    order_id: str = ""
    category: str = "其他"
    subcategory: str = ""
    raw: dict[str, str] = field(default_factory=dict)

    @property
    def text_blob(self) -> str:
        return f"{self.counterparty}_{self.description}_{self.raw_category}"

    def fingerprint(self) -> str:
        if self.order_id:
            basis = f"{self.source}:{self.order_id}"
        else:
            basis = "|".join(
                [
                    self.source,
                    self.occurred_at.isoformat(sep=" "),
                    f"{self.amount:.2f}",
                    self.counterparty,
                    self.description,
                ]
            )
        return hashlib.sha256(basis.encode("utf-8")).hexdigest()

    def to_dict(self) -> dict[str, Any]:
        return {
            "occurred_at": self.occurred_at.isoformat(sep=" "),
            "amount": f"{self.amount:.2f}",
            "direction": self.direction,
            "source": self.source,
            "counterparty": self.counterparty,
            "description": self.description,
            "raw_category": self.raw_category,
            "category": self.category,
            "subcategory": self.subcategory,
            "payment_method": self.payment_method,
            "status": self.status,
            "order_id": self.order_id,
            "fingerprint": self.fingerprint(),
            "raw": self.raw,
        }

    def raw_json(self) -> str:
        return json.dumps(self.raw, ensure_ascii=False)


class Parser:
    key = ""
    label = ""
    required: tuple[str, ...] = ()

    def match(self, columns: list[str]) -> bool:
        have = set(columns)
        return all(name in have for name in self.required)

    def parse(self, columns: list[str], rows: list[list[str]]) -> list[ParsedRow]:
        raise NotImplementedError

    def row_map(self, columns: list[str], row: list[str]) -> dict[str, str]:
        mapped: dict[str, str] = {}
        for index, name in enumerate(columns):
            mapped[name] = clean_cell(row[index]) if index < len(row) else ""
        return mapped
