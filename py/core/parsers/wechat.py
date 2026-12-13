from __future__ import annotations

from .base import Parser, ParsedRow, parse_amount, parse_datetime, map_direction, refund_in_status, should_ignore


class WechatParser(Parser):
    key = "wechat"
    label = "微信"
    required = ("交易时间", "交易对方", "金额(元)")

    def parse(self, columns: list[str], rows: list[list[str]]) -> list[ParsedRow]:
        parsed: list[ParsedRow] = []
        for row in rows:
            data = self.row_map(columns, row)
            occurred = parse_datetime(data.get("交易时间"))
            if occurred is None:
                continue
            amount = parse_amount(data.get("金额(元)"))
            status = data.get("当前状态", "")
            amount = refund_in_status(status, amount)
            direction = map_direction(data.get("收/支"))
            if should_ignore(status, direction, amount):
                direction = "ignore"
            parsed.append(
                ParsedRow(
                    occurred_at=occurred,
                    amount=amount.copy_abs(),
                    direction=direction,
                    source=self.key,
                    counterparty=data.get("交易对方", ""),
                    description=data.get("商品", ""),
                    raw_category=data.get("交易类型", ""),
                    payment_method=data.get("支付方式", ""),
                    status=status,
                    order_id=data.get("交易单号") or data.get("商户单号") or "",
                    raw=data,
                )
            )
        return parsed
