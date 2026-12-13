"""CLI 命令行入口。

只负责：环境准备 -> 通过 dispatch 完成建库引导 -> 启动 HTTP 服务。
不直接导入 core 内部模块，不含业务逻辑。
"""
from __future__ import annotations

import os
import sys
from pathlib import Path


def main() -> int:
    # 保证无论从哪个目录调用，core / entrypoints 都能按本包布局导入
    project_root = Path(__file__).resolve().parents[2]
    if str(project_root) not in sys.path:
        sys.path.insert(0, str(project_root))

    if sys.platform == "win32":
        os.environ.setdefault("PYTHONUTF8", "1")
        os.environ.setdefault("PYTHONIOENCODING", "utf-8")

    from core import dispatch

    dispatch("configure")
    dispatch("init_db")

    import threading
    import uvicorn
    import webbrowser

    host = os.environ.get("FLOW_HOST", "127.0.0.1")
    port = int(os.environ.get("FLOW_PORT", "8011"))
    url = f"http://{host}:{port}/"
    print(f"flow-analyzer  {url}", flush=True)
    if os.environ.get("FLOW_NO_BROWSER") != "1":
        threading.Timer(1.2, lambda: webbrowser.open(url)).start()
    uvicorn.run(
        "entrypoints.http_server.main:create_app",
        factory=True,
        host=host,
        port=port,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
