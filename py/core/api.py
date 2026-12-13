"""flow-analyzer 业务模块统一入口。

所有调用方（HTTP 服务、CLI、后续 MCP 适配器）只通过 dispatch() 使用业务能力，
不直接接触本包内部的模块。业务错误以 ValueError（参数/规则问题）、
KeyError（记录不存在）抛出，返回值与原各业务函数完全一致。
"""
from __future__ import annotations

import pathlib
from datetime import datetime
from typing import Any, Callable

from sqlalchemy.orm import Session

from . import database as _database
from .import_service import import_file, preview_file
from .ledger import delete_entries, entry_to_dict, list_entries, list_grouped_entries, list_owners, update_entry
from .parsers.detect import list_platforms
from .reports import build_report
from .rules import (
    add_category,
    add_family,
    add_keywords,
    add_subcategory,
    delete_category,
    delete_family,
    delete_keyword,
    delete_subcategory,
    list_family,
    list_rules,
    rename_category,
    rename_subcategory,
)
from .settings import load_settings, save_settings
from .seed import rebuild_from_seeds
from .snapshot import force_reclassify, load_applied_backup

_DT_FORMATS = ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d")


def _parse_dt(value: str | datetime | None) -> datetime | None:
    """start/end 兼容字符串和 datetime；字符串格式与原 HTTP 层 parse_dt 一致。"""
    if value is None or isinstance(value, datetime):
        return value
    for fmt in _DT_FORMATS:
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue
    raise ValueError("时间格式不对")


def _do_list_platforms(session: Session, params: dict) -> dict:
    return {"items": list_platforms()}


def _do_preview_file(session: Session, params: dict) -> dict:
    return preview_file(
        session,
        params.get("filename", ""),
        params.get("payload") or b"",
        source_hint=params.get("source_hint", ""),
        owner=params.get("owner", ""),
    )


def _do_import_file(session: Session, params: dict) -> dict:
    return import_file(
        session,
        params.get("filename", ""),
        params.get("payload") or b"",
        source_hint=params.get("source_hint", ""),
        owner=params.get("owner", ""),
        progress=params.get("progress"),
    )


def _do_list_entries(session: Session, params: dict) -> dict:
    limit = int(params.get("limit", 200))
    offset = int(params.get("offset", 0))
    rows, total = list_entries(
        session,
        q=params.get("q", ""),
        source=params.get("source", ""),
        category=params.get("category", ""),
        owner=params.get("owner", ""),
        direction=params.get("direction", ""),
        start=_parse_dt(params.get("start")),
        end=_parse_dt(params.get("end")),
        include_ignore=bool(params.get("include_ignore", False)),
        limit=limit,
        offset=offset,
    )
    return {"total": total, "limit": limit, "offset": offset, "items": [entry_to_dict(row) for row in rows]}


def _do_list_grouped_entries(session: Session, params: dict) -> dict:
    limit = int(params.get("limit", 50))
    offset = int(params.get("offset", 0))
    groups, total = list_grouped_entries(
        session,
        q=params.get("q", ""),
        source=params.get("source", ""),
        category=params.get("category", ""),
        owner=params.get("owner", ""),
        direction=params.get("direction", ""),
        start=_parse_dt(params.get("start")),
        end=_parse_dt(params.get("end")),
        include_ignore=bool(params.get("include_ignore", False)),
        limit=limit,
        offset=offset,
        sort=params.get("sort", "time_desc"),
    )
    return {"total": total, "limit": limit, "offset": offset, "groups": groups}


def _do_update_entry(session: Session, params: dict) -> dict:
    entry = update_entry(session, int(params["entry_id"]), params.get("category"), params.get("direction"))
    return entry_to_dict(entry)


def _do_build_report(session: Session, params: dict) -> dict:
    return build_report(
        session,
        grain=params.get("grain", "month"),
        kind=params.get("kind", "expense"),
        owner=params.get("owner", ""),
        start=_parse_dt(params.get("start")),
        end=_parse_dt(params.get("end")),
    )


def _do_get_rules(session: Session, params: dict) -> dict:
    backup = load_applied_backup() or {}
    return {
        "items": list_rules(session),
        "applied_at": backup.get("applied_at"),
        "fingerprint": backup.get("fingerprint"),
        "settings": load_settings(),
    }


def _do_get_settings(session: Session, params: dict) -> dict:
    return load_settings()


def _do_save_settings(session: Session, params: dict) -> dict:
    return save_settings(params.get("payload") or {})


def _do_force_reclassify(session: Session, params: dict) -> dict:
    return force_reclassify(session, progress=params.get("progress"))


def _do_rebuild_from_seeds(session: Session, params: dict) -> dict:
    """清空分类体系，按 seeds/keywords.json 重建并重算流水。"""
    return rebuild_from_seeds(session)


def _do_add_keywords(session: Session, params: dict) -> dict:
    return add_keywords(session, params.get("category", ""), params.get("raw", ""))


def _do_add_category(session: Session, params: dict) -> dict:
    return add_category(session, params.get("name", ""))


def _do_rename_category(session: Session, params: dict) -> dict:
    return rename_category(session, params.get("old_name", ""), params.get("new_name", ""))


def _do_delete_category(session: Session, params: dict) -> dict:
    return delete_category(session, params.get("name", ""))


def _do_add_subcategory(session: Session, params: dict) -> dict:
    return add_subcategory(session, params.get("primary", ""), params.get("name", ""))


def _do_rename_subcategory(session: Session, params: dict) -> dict:
    return rename_subcategory(
        session,
        params.get("primary", ""),
        params.get("old_name", ""),
        params.get("new_name", ""),
    )


def _do_delete_subcategory(session: Session, params: dict) -> dict:
    return delete_subcategory(session, params.get("primary", ""), params.get("name", ""))


def _do_delete_keyword(session: Session, params: dict) -> dict:
    return delete_keyword(session, int(params["keyword_id"]))


def _do_list_family(session: Session, params: dict) -> dict:
    return {"items": list_family(session)}


def _do_add_family(session: Session, params: dict) -> dict:
    return add_family(session, params.get("name", ""))


def _do_delete_family(session: Session, params: dict) -> dict:
    return delete_family(session, int(params["account_id"]))


def _do_list_owners(session: Session, params: dict) -> dict:
    return {"items": list_owners(session)}


def _do_delete_entries(session: Session, params: dict) -> dict:
    ids = params.get("ids") or []
    return delete_entries(session, ids)


def _do_configure(session: Session, params: dict) -> dict:
    """配置数据库引擎（path 不传则用默认/环境变量路径）。"""
    path = params.get("path")
    _database.configure(pathlib.Path(path) if path else None)
    return {"ok": True}


def _do_init_db(session: Session, params: dict) -> dict:
    """建表 + 播种 + 应用规则（幂等）。"""
    _database.init_db()
    return {"ok": True}


def _do_begin_session(session: Session, params: dict) -> Session:
    """开一个由调用方管理生命周期的会话（配合 commit/rollback/close_session）。"""
    if _database.SessionLocal is None:
        _database.configure()
    return _database.SessionLocal()


def _do_commit_session(session: Session, params: dict) -> dict:
    params["session"].commit()
    return {"ok": True}


def _do_rollback_session(session: Session, params: dict) -> dict:
    params["session"].rollback()
    return {"ok": True}


def _do_close_session(session: Session, params: dict) -> dict:
    params["session"].close()
    return {"ok": True}


_ACTIONS: dict[str, Callable[[Session, dict], Any]] = {
    "list_platforms": _do_list_platforms,
    "preview_file": _do_preview_file,
    "import_file": _do_import_file,
    "list_entries": _do_list_entries,
    "list_grouped_entries": _do_list_grouped_entries,
    "update_entry": _do_update_entry,
    "build_report": _do_build_report,
    "get_rules": _do_get_rules,
    "get_settings": _do_get_settings,
    "save_settings": _do_save_settings,
    "force_reclassify": _do_force_reclassify,
    "rebuild_from_seeds": _do_rebuild_from_seeds,
    "add_keywords": _do_add_keywords,
    "delete_keyword": _do_delete_keyword,
    "add_category": _do_add_category,
    "rename_category": _do_rename_category,
    "delete_category": _do_delete_category,
    "add_subcategory": _do_add_subcategory,
    "rename_subcategory": _do_rename_subcategory,
    "delete_subcategory": _do_delete_subcategory,
    "list_family": _do_list_family,
    "add_family": _do_add_family,
    "delete_family": _do_delete_family,
    "list_owners": _do_list_owners,
    "delete_entries": _do_delete_entries,
    "configure": _do_configure,
    "init_db": _do_init_db,
    "begin_session": _do_begin_session,
    "commit_session": _do_commit_session,
    "rollback_session": _do_rollback_session,
    "close_session": _do_close_session,
}


def list_actions() -> list[str]:
    """当前支持的业务操作名（供适配器做能力发现）。"""
    return sorted(_ACTIONS)


def dispatch(action: str, params: dict | None = None, *, session: Session | None = None) -> Any:
    """业务模块唯一对外入口。

    action：业务操作名，见 list_actions()。
    params：该操作的参数字典（如 filename/payload/q/limit 等）。
    session：调用方自带会话（如 HTTP 请求的 get_db 会话）时传入，事务由调用方管理；
             传 None 时内部自建会话并自动 commit / rollback / close。
    """
    handler = _ACTIONS.get(action)
    if handler is None:
        raise ValueError(f"未知业务操作：{action}")
    payload = dict(params or {})
    if session is not None:
        return handler(session, payload)
    if _database.SessionLocal is None:
        _database.configure()
    own = _database.SessionLocal()
    try:
        result = handler(own, payload)
        own.commit()
        return result
    except Exception:
        own.rollback()
        raise
    finally:
        own.close()
