from __future__ import annotations

import os
from pathlib import Path

from sqlalchemy import create_engine, event, inspect, text
from sqlalchemy.engine import URL
from sqlalchemy.orm import DeclarativeBase, Session, sessionmaker

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_DB = ROOT / "db" / "flow.db"


class Base(DeclarativeBase):
    pass


engine = None
SessionLocal = None


def resolve_data_path(raw: str | os.PathLike[str]) -> Path:
    path = Path(raw).expanduser()
    if not path.is_absolute():
        path = ROOT / path
    return path.resolve()


def sqlite_url(path: Path) -> URL:
    # URL.create keeps Windows drive letters and backslashes out of URL parsing.
    return URL.create("sqlite+pysqlite", database=str(path.resolve()))


def db_path() -> Path:
    raw = os.environ.get("FLOW_DB_PATH", str(DEFAULT_DB))
    path = resolve_data_path(raw)
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def make_engine(path: Path | None = None):
    target = (path or db_path()).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    engine = create_engine(
        sqlite_url(target),
        echo=False,
        future=True,
        connect_args={"check_same_thread": False, "timeout": 30},
    )

    @event.listens_for(engine, "connect")
    def _set_sqlite_pragmas(dbapi_conn, _record) -> None:
        # WAL：允许多进程并发读写，避免 database is locked；
        # synchronous=NORMAL 是 WAL 的推荐搭档，不改变任何业务结果。
        cursor = dbapi_conn.cursor()
        cursor.execute("PRAGMA journal_mode=WAL")
        cursor.execute("PRAGMA synchronous=NORMAL")
        cursor.execute("PRAGMA busy_timeout=30000")
        cursor.close()

    return engine


def configure(path: Path | None = None):
    global engine, SessionLocal
    engine = make_engine(path)
    SessionLocal = sessionmaker(bind=engine, autoflush=False, autocommit=False, future=True)
    return engine


def get_db():
    if SessionLocal is None:
        configure()
    session = SessionLocal()
    try:
        yield session
        session.commit()
    except Exception:
        session.rollback()
        raise
    finally:
        session.close()


def _ensure_origin_columns() -> None:
    inspector = inspect(engine)
    tables = set(inspector.get_table_names())
    for table in ("category_rules", "category_keywords"):
        if table not in tables:
            continue
        columns = {col["name"] for col in inspector.get_columns(table)}
        if "origin" in columns:
            continue
        with engine.begin() as conn:
            conn.execute(text(f"ALTER TABLE {table} ADD COLUMN origin VARCHAR(20) DEFAULT 'system'"))


def _ensure_subcategory_column() -> None:
    inspector = inspect(engine)
    if "ledger_entries" not in set(inspector.get_table_names()):
        return
    columns = {col["name"] for col in inspector.get_columns("ledger_entries")}
    if "subcategory" in columns:
        return
    with engine.begin() as conn:
        conn.execute(text("ALTER TABLE ledger_entries ADD COLUMN subcategory VARCHAR(40) DEFAULT ''"))


def _ensure_owner_columns() -> None:
    inspector = inspect(engine)
    tables = set(inspector.get_table_names())
    if "ledger_entries" in tables:
        columns = {col["name"] for col in inspector.get_columns("ledger_entries")}
        if "owner" not in columns:
            with engine.begin() as conn:
                conn.execute(text("ALTER TABLE ledger_entries ADD COLUMN owner VARCHAR(40) DEFAULT ''"))
    if "import_batches" in tables:
        columns = {col["name"] for col in inspector.get_columns("import_batches")}
        if "owner" not in columns:
            with engine.begin() as conn:
                conn.execute(text("ALTER TABLE import_batches ADD COLUMN owner VARCHAR(40) DEFAULT ''"))


def init_db(session: Session | None = None) -> None:
    from . import models  # noqa: F401
    from .seed import seed_defaults
    from .snapshot import apply_if_rules_changed

    if engine is None:
        configure()
    Base.metadata.create_all(engine)
    _ensure_origin_columns()
    _ensure_subcategory_column()
    _ensure_owner_columns()
    own = session is None
    db = session or SessionLocal()
    try:
        seed_defaults(db)
        apply_if_rules_changed(db)
        db.commit()
    finally:
        if own:
            db.close()
