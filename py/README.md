# flow_analyzer

独立的账单分析服务：导入支付宝 / 微信 / 京东导出，分类、查询、报表。

可以单独启动，也可以把应用挂到 yufeng-home 的 `/flow/`。数据和配置都在本仓库，不进 home。

需要 Python 3.11+，依赖见 `requirements.txt`。

## 目录结构

```
core/                       纯净业务内核，不耦合 HTTP / Web / CLI
├── api.py                  唯一入口 dispatch(action, params, session=None)
├── database.py             数据库引擎 / 会话 / 建表迁移（SQLite，WAL 模式）
├── models.py               ORM 模型
├── taxonomy.py             固定分类体系 + 单层关键词扫描
├── catalog.py              用户关键词文件读写
├── seed.py                 播种 + 旧数据迁移
├── classify.py             单行 / 全量分类、转账识别
├── import_service.py       解析 → 分类 → 去重 → 入库
├── ledger.py               流水查询 / 按对方分组 / 更新
├── reports.py              报表聚合（含一级 / 二级嵌套 category_tree）
├── rules.py                分类规则 / 关键词 / 家庭账户管理
├── settings.py             设置读写
├── snapshot.py             规则快照 + 强制重分类
├── parsers/                支付宝 / 微信 / 京东解析
└── seed/                   分类、渠道、映射、家人等种子数据（随包）

entrypoints/                所有交互入口（只做参数处理，业务一律走 core.dispatch）
├── http_server/            网页服务：main.py + static/
└── cli/main.py             命令行入口（启动网页服务）

tests/test_refactor.py      重构一致性校验：对比重构前代码的输出
```

## 配置

- 固定分类体系：`core/seed/subcategories.txt`（7 个一级 + 对应二级，禁止新增 / 删除分类，只能往固定二级里加关键词）
- 用户关键词：`db/user-categories.txt`（页面上往固定二级加的词写这里，格式 `一级/二级:词1|词2`）
- 流水库：`db/flow.db`（WAL 模式，支持网页进程与 Celery worker 并发访问）

### 固定分类体系

一级分类（7 个）：收入所得、衣食消费、生活缴费、交通出行、教育医疗、资债杂项、其他

一笔账单扫完全部二级关键词，最长命中决定（一级 + 二级）；未命中归「其他」。

环境变量（可选）：

- `FLOW_HOST` 默认 `127.0.0.1`
- `FLOW_PORT` 默认 `8011`
- `FLOW_DB_PATH` 默认 `db/flow.db`
- `FLOW_USER_RULES_PATH` 默认 `db/user-categories.txt`
- `FLOW_NO_BROWSER` 设为 `1` 时启动后不自动打开浏览器

## 启动

Windows 双击 `start.bat`，或命令行：

```bat
start.bat
```

Linux / macOS：

```bash
./start.sh
```

默认使用 `%USERPROFILE%\.venv` 的解释器（可用环境变量 `FLOW_PYTHON` 指定其他解释器）。启动后自动打开 <http://127.0.0.1:8011/>。

也可以直接运行：

```bash
python -m pip install -r requirements.txt
python entrypoints/cli/main.py
```

## 挂到 home

home 只 `mount` 本应用，不保存账单配置。home 仓库里不要放 `flow` 源码或 `flow.db`。

挂进 home 后，**导入账单与「重新分类」走 home 的 Celery 队列**（需要 Redis + worker 在跑）：上传文件先暂存到 home 的 `data/flow-staging/`，接口立即返回 `job_id`，进度和结果在 home 的 `/jobs` 页查看，完成后前端自动刷新台账。账单数据与分类配置仍只存在本仓库的 `db/` 下，只有任务台账落在 home。

脱离 home 单独启动时，导入等操作自动回退为同步执行。
