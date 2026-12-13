"""flow-analyzer 独立业务模块（app/core）。

纯业务计算代码全部收拢在本包：账单解析（parsers）、分类体系（taxonomy）、
导入（import_service）、流水（ledger）、报表（reports）、规则（rules）、
设置（settings）、快照（snapshot）、种子与迁移（seed/catalog）、数据库与模型
（database/models）。本包不含任何 HTTP / UI / 队列代码。

对外只暴露一个统一入口函数 dispatch（见 api.py）。
"""
from __future__ import annotations

from .api import dispatch, list_actions

__all__ = ["dispatch", "list_actions"]
