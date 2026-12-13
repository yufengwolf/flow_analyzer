from __future__ import annotations

from datetime import datetime
from decimal import Decimal

from sqlalchemy import DateTime, ForeignKey, Numeric, String, Text, UniqueConstraint
from sqlalchemy.orm import Mapped, mapped_column, relationship

from .database import Base


class AppMeta(Base):
    """键值标志位（播种状态等），与 web 版 app_meta 表保持一致。"""

    __tablename__ = "app_meta"

    key: Mapped[str] = mapped_column(String(80), primary_key=True)
    value: Mapped[str] = mapped_column(Text, default="")


class Category(Base):
    """一级分类。首次启动播种 7 个系统分类，之后完全由用户增删改。"""

    __tablename__ = "categories"

    id: Mapped[int] = mapped_column(primary_key=True)
    name: Mapped[str] = mapped_column(String(40), unique=True)
    sort: Mapped[int] = mapped_column(default=0)
    origin: Mapped[str] = mapped_column(String(20), default="system")


class Subcategory(Base):
    """二级分类。默认不预置，由用户自行添加；「未分类」为隐式保留桶，不入表。"""

    __tablename__ = "subcategories"
    __table_args__ = (UniqueConstraint("primary_name", "name", name="uq_subcategory"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    primary_name: Mapped[str] = mapped_column(String(40), index=True)
    name: Mapped[str] = mapped_column(String(40))
    sort: Mapped[int] = mapped_column(default=0)
    origin: Mapped[str] = mapped_column(String(20), default="user")


class CategoryKeyword(Base):
    __tablename__ = "category_keywords"
    __table_args__ = (UniqueConstraint("category", "word", name="uq_category_word"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    category: Mapped[str] = mapped_column(String(40), index=True)
    word: Mapped[str] = mapped_column(String(80))
    sort: Mapped[int] = mapped_column(default=0)
    origin: Mapped[str] = mapped_column(String(20), default="system")


class FamilyAccount(Base):
    __tablename__ = "family_accounts"

    id: Mapped[int] = mapped_column(primary_key=True)
    name: Mapped[str] = mapped_column(String(80), unique=True)


class ImportBatch(Base):
    __tablename__ = "import_batches"

    id: Mapped[int] = mapped_column(primary_key=True)
    filename: Mapped[str] = mapped_column(String(260))
    source: Mapped[str] = mapped_column(String(40), default="")
    owner: Mapped[str] = mapped_column(String(40), default="")
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.now)
    row_count: Mapped[int] = mapped_column(default=0)
    inserted: Mapped[int] = mapped_column(default=0)
    skipped: Mapped[int] = mapped_column(default=0)
    entries: Mapped[list["LedgerEntry"]] = relationship(back_populates="batch")


class LedgerEntry(Base):
    __tablename__ = "ledger_entries"
    __table_args__ = (UniqueConstraint("fingerprint", name="uq_ledger_fingerprint"),)

    id: Mapped[int] = mapped_column(primary_key=True)
    occurred_at: Mapped[datetime] = mapped_column(DateTime, index=True)
    amount: Mapped[Decimal] = mapped_column(Numeric(12, 2))
    direction: Mapped[str] = mapped_column(String(20), index=True)
    source: Mapped[str] = mapped_column(String(40), index=True)
    counterparty: Mapped[str] = mapped_column(String(200), default="")
    description: Mapped[str] = mapped_column(String(500), default="")
    raw_category: Mapped[str] = mapped_column(String(80), default="")
    category: Mapped[str] = mapped_column(String(40), default="未分类", index=True)
    subcategory: Mapped[str] = mapped_column(String(40), default="")
    payment_method: Mapped[str] = mapped_column(String(80), default="")
    status: Mapped[str] = mapped_column(String(80), default="")
    order_id: Mapped[str] = mapped_column(String(80), default="")
    owner: Mapped[str] = mapped_column(String(40), default="", index=True)
    fingerprint: Mapped[str] = mapped_column(String(64), index=True)
    import_batch_id: Mapped[int | None] = mapped_column(ForeignKey("import_batches.id"))
    raw_json: Mapped[str] = mapped_column(Text, default="{}")
    batch: Mapped[ImportBatch | None] = relationship(back_populates="entries")
