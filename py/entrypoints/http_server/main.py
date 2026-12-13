"""HTTP 网页服务入口。

只做三件事：解析 HTTP 参数 -> 调 core.dispatch -> 把结果/错误格式化成 HTTP 响应。
不写任何业务逻辑，也不直接导入 core 内部模块（会话/建库均通过 dispatch 完成）。
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

from fastapi import Depends, FastAPI, File, Form, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from starlette.middleware.base import BaseHTTPMiddleware
from starlette.requests import Request
from starlette.responses import Response

from core import dispatch

STATIC_DIR = Path(__file__).resolve().parent / "static"


class _NoCacheStaticFiles(StaticFiles):
    """静态文件一律 no-cache，避免改完代码浏览器还吃旧缓存。"""

    def file_response(self, *args, **kwargs):
        response = super().file_response(*args, **kwargs)
        response.headers["Cache-Control"] = "no-cache"
        return response


class AllowFrameMiddleware(BaseHTTPMiddleware):
    async def dispatch(self, request: Request, call_next) -> Response:
        response = await call_next(request)
        response.headers["Content-Security-Policy"] = "frame-ancestors 'self'"
        if "x-frame-options" in response.headers:
            del response.headers["x-frame-options"]
        return response


def parse_dt(value: str | None) -> datetime | None:
    if not value:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue
    raise HTTPException(status_code=400, detail="时间格式不对")


def db_session():
    """请求级会话：全部通过 dispatch 获取/提交/回滚/关闭。"""
    db = dispatch("begin_session")
    try:
        yield db
    except Exception:
        dispatch("rollback_session", {"session": db})
        raise
    else:
        dispatch("commit_session", {"session": db})
    finally:
        dispatch("close_session", {"session": db})


def create_app() -> FastAPI:
    app = FastAPI(title="flow-analyzer", version="0.2.2")
    app.add_middleware(AllowFrameMiddleware)
    dispatch("configure")
    dispatch("init_db")

    @app.get("/api/health")
    def health() -> dict:
        return {"status": "ok"}

    @app.get("/api/platforms")
    def platforms() -> dict:
        return dispatch("list_platforms")

    @app.post("/api/preview")
    async def preview(
        file: UploadFile = File(...),
        source: str = Form(""),
        owner: str = Form(""),
        db=Depends(db_session),
    ) -> dict:
        payload = await file.read()
        try:
            return dispatch(
                "preview_file",
                {"filename": file.filename or "upload.csv", "payload": payload, "source_hint": source, "owner": owner},
                session=db,
            )
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @app.post("/api/import")
    async def import_upload(
        file: UploadFile = File(...),
        source: str = Form(""),
        owner: str = Form(""),
        db=Depends(db_session),
    ) -> dict:
        """同步导入账单。"""
        payload = await file.read()
        filename = file.filename or "upload.csv"
        try:
            return dispatch(
                "import_file",
                {"filename": filename, "payload": payload, "source_hint": source, "owner": owner.strip()},
                session=db,
            )
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @app.get("/api/ledger")
    def ledger(
        q: str = "",
        source: str = "",
        category: str = "",
        owner: str = "",
        direction: str = "",
        start: str = "",
        end: str = "",
        include_ignore: bool = False,
        limit: int = Query(default=50, ge=1, le=200),
        offset: int = Query(default=0, ge=0),
        db=Depends(db_session),
    ) -> dict:
        return dispatch(
            "list_entries",
            {
                "q": q,
                "source": source,
                "category": category,
                "owner": owner,
                "direction": direction,
                "start": parse_dt(start),
                "end": parse_dt(end),
                "include_ignore": include_ignore,
                "limit": limit,
                "offset": offset,
            },
            session=db,
        )

    @app.get("/api/ledger/groups")
    def ledger_groups(
        q: str = "",
        source: str = "",
        category: str = "",
        owner: str = "",
        direction: str = "",
        start: str = "",
        end: str = "",
        include_ignore: bool = False,
        sort: str = "time_desc",
        limit: int = Query(default=50, ge=1, le=200),
        offset: int = Query(default=0, ge=0),
        db=Depends(db_session),
    ) -> dict:
        return dispatch(
            "list_grouped_entries",
            {
                "q": q,
                "source": source,
                "category": category,
                "owner": owner,
                "direction": direction,
                "start": parse_dt(start),
                "end": parse_dt(end),
                "include_ignore": include_ignore,
                "sort": sort,
                "limit": limit,
                "offset": offset,
            },
            session=db,
        )

    @app.delete("/api/ledger/delete")
    def delete_ledger_entries(payload: dict, db=Depends(db_session)) -> dict:
        ids = payload.get("ids") or []
        if not ids:
            raise HTTPException(status_code=400, detail="请指定要删除的记录 ID 列表")
        return dispatch("delete_entries", {"ids": ids}, session=db)

    @app.patch("/api/ledger/{entry_id}")
    def patch_ledger(
        entry_id: int,
        payload: dict,
        db=Depends(db_session),
    ) -> dict:
        try:
            return dispatch(
                "update_entry",
                {"entry_id": entry_id, "category": payload.get("category"), "direction": payload.get("direction")},
                session=db,
            )
        except KeyError as exc:
            raise HTTPException(status_code=404, detail="记录不存在") from exc

    @app.get("/api/reports")
    def reports(
        grain: str = "month",
        kind: str = "expense",
        owner: str = "",
        start: str = "",
        end: str = "",
        db=Depends(db_session),
    ) -> dict:
        return dispatch(
            "build_report",
            {"grain": grain, "kind": kind, "owner": owner, "start": parse_dt(start), "end": parse_dt(end)},
            session=db,
        )

    @app.get("/api/owners")
    def owners(db=Depends(db_session)) -> dict:
        return dispatch("list_owners", session=db)

    @app.get("/api/rules")
    def rules(db=Depends(db_session)) -> dict:
        return dispatch("get_rules", session=db)

    @app.get("/api/settings")
    def get_settings() -> dict:
        return dispatch("get_settings")

    @app.patch("/api/settings")
    def patch_settings(payload: dict) -> dict:
        return dispatch("save_settings", {"payload": payload})

    @app.post("/api/reclassify")
    def reclassify(db=Depends(db_session)) -> dict:
        """按当前规则全量重新分类（同步执行）。"""
        return dispatch("force_reclassify", session=db)

    @app.post("/api/rules/rebuild-seeds")
    def rebuild_seeds(db=Depends(db_session)) -> dict:
        """清空一级 / 二级 / 关键词，按 seeds/keywords.json 重建并重算流水。"""
        return dispatch("rebuild_from_seeds", session=db)

    @app.post("/api/rules/categories")
    def create_category(payload: dict, db=Depends(db_session)) -> dict:
        try:
            return dispatch("add_category", {"name": payload.get("name", "")}, session=db)
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @app.patch("/api/rules/categories")
    def rename_category(payload: dict, db=Depends(db_session)) -> dict:
        try:
            return dispatch(
                "rename_category",
                {"old_name": payload.get("old_name", ""), "new_name": payload.get("new_name", "")},
                session=db,
            )
        except KeyError as exc:
            raise HTTPException(status_code=404, detail="分类不存在") from exc
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @app.delete("/api/rules/categories")
    def remove_category(category: str, db=Depends(db_session)) -> dict:
        try:
            return dispatch("delete_category", {"name": category}, session=db)
        except KeyError as exc:
            raise HTTPException(status_code=404, detail="分类不存在") from exc

    @app.post("/api/rules/subcategories")
    def create_subcategory(payload: dict, db=Depends(db_session)) -> dict:
        try:
            return dispatch(
                "add_subcategory",
                {"primary": payload.get("primary", ""), "name": payload.get("name", "")},
                session=db,
            )
        except KeyError as exc:
            raise HTTPException(status_code=404, detail="一级分类不存在") from exc
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @app.patch("/api/rules/subcategories")
    def rename_subcategory(payload: dict, db=Depends(db_session)) -> dict:
        try:
            return dispatch(
                "rename_subcategory",
                {
                    "primary": payload.get("primary", ""),
                    "old_name": payload.get("old_name", ""),
                    "new_name": payload.get("new_name", ""),
                },
                session=db,
            )
        except KeyError as exc:
            raise HTTPException(status_code=404, detail="二级分类不存在") from exc
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @app.delete("/api/rules/subcategories")
    def remove_subcategory(primary: str, name: str, db=Depends(db_session)) -> dict:
        try:
            return dispatch(
                "delete_subcategory", {"primary": primary, "name": name}, session=db
            )
        except KeyError as exc:
            raise HTTPException(status_code=404, detail="二级分类不存在") from exc

    @app.post("/api/rules/keywords")
    def create_keyword(payload: dict, db=Depends(db_session)) -> dict:
        category = str(payload.get("category") or "").strip()
        word = str(payload.get("word") or "").strip()
        if not category or not word:
            raise HTTPException(status_code=400, detail="分类和关键词都要填")
        try:
            return dispatch("add_keywords", {"category": category, "raw": word}, session=db)
        except KeyError as exc:
            raise HTTPException(status_code=404, detail="一级分类不存在") from exc
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

    @app.delete("/api/rules/keywords/{keyword_id}")
    def remove_keyword(keyword_id: int, db=Depends(db_session)) -> dict:
        try:
            return dispatch("delete_keyword", {"keyword_id": keyword_id}, session=db)
        except KeyError as exc:
            raise HTTPException(status_code=404, detail="关键词不存在") from exc

    @app.get("/api/family")
    def family(db=Depends(db_session)) -> dict:
        return dispatch("list_family", session=db)

    @app.post("/api/family")
    def create_family(payload: dict, db=Depends(db_session)) -> dict:
        name = str(payload.get("name") or "").strip()
        if not name:
            raise HTTPException(status_code=400, detail="名字不能空")
        return dispatch("add_family", {"name": name}, session=db)

    @app.delete("/api/family/{account_id}")
    def remove_family(account_id: int, db=Depends(db_session)) -> dict:
        return dispatch("delete_family", {"account_id": account_id}, session=db)

    @app.get("/")
    def index() -> FileResponse:
        return FileResponse(
            STATIC_DIR / "index.html",
            headers={"Cache-Control": "no-cache"},
        )

    app.mount("/static", _NoCacheStaticFiles(directory=STATIC_DIR), name="static")
    return app
