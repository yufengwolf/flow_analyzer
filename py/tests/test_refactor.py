"""重构一致性校验。

在【重构前代码】（git 指定 ref，默认 HEAD）与【重构后 skill_bill】上，用完全相同的
输入序列执行 38 步操作，逐步对比结果，验证重构没有破坏原有逻辑：

  old_http      重构前代码走 HTTP 接口（app.main）
  new_http      重构后代码走 HTTP 接口（entrypoints.http_server.main，内部只调 dispatch）
  new_dispatch  重构后代码直接走统一入口 core.dispatch

判定：old_http == new_http（重构前后一致）；new_dispatch == new_http（统一入口与
HTTP 输出一致）。每次执行使用独立临时数据库。

直接运行：
    python tests/test_refactor.py
    python tests/test_refactor.py --old-ref <sha>
也可以 pytest 收集执行：
    pytest tests/test_refactor.py
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tarfile
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]          # flow_analyzer（新结构即仓库根）

# ---------------------------------------------------------------------------
# 电池脚本：每种 flavor 一个独立进程，跑同一套操作序列，输出 JSON 结果。
# ---------------------------------------------------------------------------
BATTERY = r'''
import json
import os
import sys


class _BlockYufengHome:
    """屏蔽 yufeng_home 导入，强制各侧都走同步路径，保证可比。"""

    def find_spec(self, fullname, path=None, target=None):
        if fullname == "yufeng_home" or fullname.startswith("yufeng_home."):
            raise ImportError("blocked for consistency check")
        return None


sys.meta_path.insert(0, _BlockYufengHome())

FLAVOR = os.environ["BATTERY_FLAVOR"]
EXPECTED_ROOT = os.path.realpath(os.environ["EXPECTED_ROOT"])

ALIPAY_CSV = """支付宝交易记录明细查询
账号:[test]
----------------------------------------
交易时间,交易分类,交易对方,对方账号,商品说明,收/支,金额,收/付款方式,交易状态,交易订单号,商家订单号,备注
2024-03-01 12:00:00,餐饮美食,星巴克,hide,拿铁,支出,32.00,余额宝,交易成功,ALI001,M1,
2024-03-01 18:00:00,转账,妈妈,hide,转账,支出,200.00,余额,交易成功,ALI002,M2,
2024-03-02 09:00:00,交通出行,滴滴出行,hide,打车,支出,18.50,花呗,交易成功,ALI003,M3,
2024-03-03 09:00:00,餐饮美食,星巴克,hide,馥芮白,支出,36.00,余额宝,交易成功,ALI004,M4,
2024-03-05 20:00:00,收入,工资,hide,3月工资,收入,8000.00,银行卡,交易成功,ALI005,M5,
2024-03-06 10:00:00,充值缴费,中国电信,hide,话费充值,支出,100.00,余额,交易成功,ALI006,M6,
2024-03-07 11:00:00,交通出行,滴滴出行,hide,快车,支出,12.30,花呗,交易成功,ALI007,M7,
""".encode("gbk")

WECHAT_CSV = """微信支付账单明细
----------------------
交易时间,交易类型,交易对方,商品,收/支,金额(元),支付方式,当前状态,交易单号,商户单号,备注
2024-03-03 08:10:00,商户消费,麦当劳,巨无霸,支出,¥28.00,零钱,支付成功,WX001,S1,
2024-03-03 09:00:00,商户消费,京东商城,京东-订单编号JD123,支出,¥99.00,零钱,支付成功,WX002,S2,
2024-03-03 10:00:00,转账,同事,/ ,不计收支,¥0.00,/,交易关闭,WX003,S3,
""".encode("utf-8")

JD_CSV = """京东账单
----------------------
交易时间,商户名称,交易说明,金额,收/付款方式,交易状态,收/支,交易分类
2024-03-04 11:00:00,京东超市,纸巾,25.00,京东小金库,交易成功,支出,日用
2024-03-04 12:00:00,京东商城,键盘,199.00(已退款20.00),白条,交易成功,支出,数码
""".encode("utf-8")


def _wrap(resp):
    try:
        body = resp.json()
    except Exception:
        body = resp.text
    return {"status": resp.status_code, "body": body}


class TestClientApi:
    def __init__(self, module_path):
        from fastapi.testclient import TestClient

        module = __import__(module_path, fromlist=["create_app"])
        self.client = TestClient(module.create_app())

    def health(self):
        return _wrap(self.client.get("/api/health"))

    def platforms(self):
        return _wrap(self.client.get("/api/platforms"))

    def preview(self, name, content, hint=""):
        return _wrap(
            self.client.post(
                "/api/preview",
                files={"file": (name, content, "text/csv")},
                data={"source": hint},
            )
        )

    def import_bill(self, name, content, hint=""):
        return _wrap(
            self.client.post(
                "/api/import",
                files={"file": (name, content, "text/csv")},
                data={"source": hint},
            )
        )

    def ledger(self, **params):
        return _wrap(self.client.get("/api/ledger", params=params))

    def groups(self, **params):
        return _wrap(self.client.get("/api/ledger/groups", params=params))

    def update_entry(self, entry_id, category, direction):
        payload = {}
        if category is not None:
            payload["category"] = category
        if direction is not None:
            payload["direction"] = direction
        return _wrap(self.client.patch(f"/api/ledger/{entry_id}", json=payload))

    def report(self, grain, kind):
        return _wrap(self.client.get("/api/reports", params={"grain": grain, "kind": kind}))

    def get_settings(self):
        return _wrap(self.client.get("/api/settings"))

    def save_settings(self, payload):
        return _wrap(self.client.patch("/api/settings", json=payload))

    def rules(self):
        return _wrap(self.client.get("/api/rules"))

    def add_keywords(self, category, word):
        return _wrap(self.client.post("/api/rules/keywords", json={"category": category, "word": word}))

    def delete_keyword(self, keyword_id):
        return _wrap(self.client.delete(f"/api/rules/keywords/{keyword_id}"))

    def family_list(self):
        return _wrap(self.client.get("/api/family"))

    def family_add(self, name):
        return _wrap(self.client.post("/api/family", json={"name": name}))

    def family_delete(self, account_id):
        return _wrap(self.client.delete(f"/api/family/{account_id}"))

    def reclassify(self):
        return _wrap(self.client.post("/api/reclassify"))

    def categories_rejected(self):
        return _wrap(self.client.post("/api/rules/categories", json={}))

    def find_keyword_id(self, word):
        body = self.rules()["body"]
        for item in body.get("items", []):
            for sub in item.get("secondaries", []):
                for kw in sub.get("keywords", []):
                    if kw.get("word") == word:
                        return kw.get("id")
        return None


class DispatchApi:
    _STATUS_BY_ERROR = {"ValueError": 400, "KeyError": 404}

    def __init__(self):
        from core import dispatch

        self.dispatch = dispatch
        dispatch("configure")
        dispatch("init_db")

    def _call(self, action, params=None):
        try:
            return {"status": 200, "body": self.dispatch(action, params)}
        except Exception as exc:
            return {
                "status": self._STATUS_BY_ERROR.get(type(exc).__name__, 500),
                "body": {"detail": str(exc)},
                "error": type(exc).__name__,
            }

    def health(self):
        return {"status": 200, "body": {"status": "ok"}}

    def platforms(self):
        return self._call("list_platforms")

    def preview(self, name, content, hint=""):
        return self._call(
            "preview_file",
            {"filename": name, "payload": content, "source_hint": hint},
        )

    def import_bill(self, name, content, hint=""):
        return self._call(
            "import_file",
            {"filename": name, "payload": content, "source_hint": hint},
        )

    def ledger(self, **params):
        return self._call("list_entries", params)

    def groups(self, **params):
        return self._call("list_grouped_entries", params)

    def update_entry(self, entry_id, category, direction):
        return self._call(
            "update_entry",
            {"entry_id": entry_id, "category": category, "direction": direction},
        )

    def report(self, grain, kind):
        return self._call("build_report", {"grain": grain, "kind": kind})

    def get_settings(self):
        return self._call("get_settings")

    def save_settings(self, payload):
        return self._call("save_settings", {"payload": payload})

    def rules(self):
        return self._call("get_rules")

    def add_keywords(self, category, word):
        return self._call("add_keywords", {"category": category, "raw": word})

    def delete_keyword(self, keyword_id):
        return self._call("delete_keyword", {"keyword_id": keyword_id})

    def family_list(self):
        return self._call("list_family")

    def family_add(self, name):
        return self._call("add_family", {"name": name})

    def family_delete(self, account_id):
        return self._call("delete_family", {"account_id": account_id})

    def reclassify(self):
        return self._call("force_reclassify")

    def categories_rejected(self):
        # 405 是纯 HTTP 行为，统一入口无对应动作；比较时该步骤跳过
        return {"status": None, "body": None}

    def find_keyword_id(self, word):
        body = self.rules()["body"]
        for item in body.get("items", []):
            for sub in item.get("secondaries", []):
                for kw in sub.get("keywords", []):
                    if kw.get("word") == word:
                        return kw.get("id")
        return None


if FLAVOR == "old_http":
    import app

    assert os.path.realpath(os.path.dirname(app.__file__)) == os.path.join(EXPECTED_ROOT, "app")
    api = TestClientApi("app.main")
elif FLAVOR == "new_http":
    import core

    assert os.path.realpath(os.path.dirname(core.__file__)) == os.path.join(EXPECTED_ROOT, "core")
    api = TestClientApi("entrypoints.http_server.main")
else:
    import core

    assert os.path.realpath(os.path.dirname(core.__file__)) == os.path.join(EXPECTED_ROOT, "core")
    api = DispatchApi()

results = []


def record(step, value):
    results.append({"step": step, **value})


record("health", api.health())
record("platforms", api.platforms())
record("preview_alipay", api.preview("alipay.csv", ALIPAY_CSV))
record("preview_jd", api.preview("jd.csv", JD_CSV))
record("import_alipay", api.import_bill("alipay.csv", ALIPAY_CSV))
record("import_wechat", api.import_bill("wechat.csv", WECHAT_CSV))
record("import_jd", api.import_bill("jd.csv", JD_CSV))
record("import_alipay_dupe", api.import_bill("alipay.csv", ALIPAY_CSV))
record("ledger_default", api.ledger(limit=10))
record("ledger_q", api.ledger(q="星巴克", limit=50))
record("ledger_category", api.ledger(category="交通出行", limit=50))
record("ledger_include_ignore", api.ledger(include_ignore="true", limit=200))
record("ledger_date_range", api.ledger(start="2024-03-03", end="2024-03-05 23:59:59", limit=50))
record("groups_amount_desc", api.groups(sort="amount_desc"))
record("groups_time_asc", api.groups(sort="time_asc", limit=5))
record("groups_default", api.groups())
record("update_entry", api.update_entry(1, "衣食消费", None))
record("update_entry_missing", api.update_entry(9999, "衣食消费", None))
record("report_month_expense", api.report("month", "expense"))
record("report_week_income", api.report("week", "income"))
record("report_year_expense", api.report("year", "expense"))
record("save_settings_off", api.save_settings({"use_subcategory": False}))
record("get_settings", api.get_settings())
record("report_flat_off", api.report("month", "expense"))
record("save_settings_on", api.save_settings({"use_subcategory": True}))
record("rules", api.rules())
record("add_keywords", api.add_keywords("衣食消费/餐饮外卖", "霸王茶姬测试"))
record("add_keywords_dup", api.add_keywords("衣食消费/餐饮外卖", "霸王茶姬测试"))
record("add_keywords_bad", api.add_keywords("不存在的分类", "x"))
kw_id = api.find_keyword_id("霸王茶姬测试") or 99999
record("delete_keyword", api.delete_keyword(kw_id))
record("delete_keyword_missing", api.delete_keyword(99999))
record("categories_rejected", api.categories_rejected())
record("family_list", api.family_list())
record("family_add", api.family_add("测试家人"))
record("family_delete", api.family_delete(2))
record("reclassify", api.reclassify())
record("ledger_final", api.ledger(include_ignore="true", limit=200))
record("groups_final", api.groups(include_ignore="true"))

print(json.dumps(results, ensure_ascii=False))
'''


def _strip_volatile(node):
    """去掉时间戳类不稳定字段（applied_at），其余逐字比较。"""
    if isinstance(node, dict):
        return {key: _strip_volatile(value) for key, value in node.items() if key != "applied_at"}
    if isinstance(node, list):
        return [_strip_volatile(item) for item in node]
    return node


def _prepare_old_code(old_ref: str, work_dir: Path) -> Path:
    old_dir = work_dir / "old_code"
    old_dir.mkdir()
    archive = work_dir / "old.tar"
    with open(archive, "wb") as handle:
        subprocess.run(
            ["git", "archive", "--format=tar", old_ref],
            cwd=str(REPO),
            check=True,
            stdout=handle,
        )
    with tarfile.open(archive) as tar:
        try:
            tar.extractall(old_dir, filter="data")
        except TypeError:  # Python < 3.12 无 filter 参数
            tar.extractall(old_dir)
    archive.unlink()
    return old_dir


def _run_battery(flavor: str, code_dir: Path, work_dir: Path) -> list:
    db_dir = work_dir / f"db_{flavor}"
    db_dir.mkdir()
    env = os.environ.copy()
    env["FLOW_DB_PATH"] = str(db_dir / "flow.db")
    env["FLOW_USER_RULES_PATH"] = str(db_dir / "user-categories.txt")
    env["BATTERY_FLAVOR"] = flavor
    env["EXPECTED_ROOT"] = str(code_dir)
    env["PYTHONIOENCODING"] = "utf-8"
    proc = subprocess.run(
        [sys.executable, "-c", BATTERY],
        cwd=str(code_dir),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if proc.returncode != 0:
        raise RuntimeError(
            f"[{flavor}] 电池脚本执行失败：\n{proc.stdout[-2000:]}\n{proc.stderr[-3000:]}"
        )
    return json.loads(proc.stdout)


def _compare(
    tag_a: str,
    results_a: list,
    tag_b: str,
    results_b: list,
    *,
    compare_error_body: bool,
) -> list[str]:
    problems: list[str] = []
    if len(results_a) != len(results_b):
        problems.append(f"步骤数不同：{tag_a}={len(results_a)} {tag_b}={len(results_b)}")
    for step_a, step_b in zip(results_a, results_b):
        name = step_a["step"]
        if name != step_b["step"]:
            problems.append(f"步骤顺序不同：{name} vs {step_b['step']}")
            continue
        if step_a["body"] is None or step_b["body"] is None:
            continue  # 一侧不支持该步骤（如纯 HTTP 的 405），跳过
        if step_a["status"] != step_b["status"]:
            problems.append(
                f"[{name}] 状态码不同：{tag_a}={step_a['status']} {tag_b}={step_b['status']}"
            )
            continue
        # dispatch / HTTP 两侧错误 detail 文案允许不同，只逐字比成功响应
        if step_a["status"] != 200 and not compare_error_body:
            continue
        if _strip_volatile(step_a["body"]) != _strip_volatile(step_b["body"]):
            problems.append(
                f"[{name}] 返回体不同：\n  {tag_a}: {json.dumps(step_a['body'], ensure_ascii=False)[:600]}\n"
                f"  {tag_b}: {json.dumps(step_b['body'], ensure_ascii=False)[:600]}"
            )
    return problems


def run_check(old_ref: str = "HEAD", work_dir: Path | None = None) -> tuple[bool, str]:
    own_dir = work_dir is None
    root = work_dir or Path(__import__("tempfile").mkdtemp(prefix="skill_bill_check_"))
    try:
        old_dir = _prepare_old_code(old_ref, root)
        old_http = _run_battery("old_http", old_dir, root)
        new_http = _run_battery("new_http", REPO, root)
        new_dispatch = _run_battery("new_dispatch", REPO, root)

        problems: list[str] = []
        problems += _compare(
            "old_http", old_http, "new_http", new_http, compare_error_body=True
        )
        problems += _compare(
            "new_dispatch", new_dispatch, "new_http", new_http, compare_error_body=False
        )

        total = len(new_http)
        if problems:
            message = f"校验失败：{len(problems)} 个问题（共 {total} 步）\n" + "\n".join(
                f" - {item}" for item in problems
            )
            return False, message
        return True, (
            f"校验通过：{total} 步全部一致\n"
            "  old_http     == new_http      （重构前后 HTTP 输出一致）\n"
            "  new_dispatch == new_http      （统一入口与 HTTP 层输出一致）"
        )
    finally:
        if own_dir:
            shutil.rmtree(root, ignore_errors=True)


def test_refactor_consistency(tmp_path) -> None:
    ok, message = run_check(work_dir=tmp_path)
    assert ok, message


def main() -> int:
    parser = argparse.ArgumentParser(description="skill_bill 重构一致性校验")
    parser.add_argument("--old-ref", default="HEAD", help="重构前代码的 git ref（默认 HEAD）")
    args = parser.parse_args()
    ok, message = run_check(old_ref=args.old_ref)
    print(message)
    return 0 if ok else 1


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        raise SystemExit(130)
