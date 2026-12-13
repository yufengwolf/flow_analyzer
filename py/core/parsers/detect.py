from __future__ import annotations

from dataclasses import dataclass
import csv
from io import StringIO
from pathlib import Path

from openpyxl import load_workbook

from .alipay import AlipayParser
from .base import Parser, ParsedRow, clean_cell
from .jd import JdParser
from .wechat import WechatParser


IMPLEMENTED: list[Parser] = [AlipayParser(), WechatParser(), JdParser()]

PLATFORM_META = [
    {"key": "alipay", "label": "支付宝", "implemented": True},
    {"key": "wechat", "label": "微信", "implemented": True},
    {"key": "jd", "label": "京东", "implemented": True},
    {"key": "douyin", "label": "抖音", "implemented": False},
    {"key": "meituan", "label": "美团", "implemented": False},
    {"key": "bank", "label": "银行卡", "implemented": False},
]

HEADER_HINTS = ("交易时间", "交易对方", "商户名称", "金额", "金额(元)", "收/支")


@dataclass(slots=True)
class ParseResult:
    source: str | None
    label: str
    columns: list[str]
    rows: list[ParsedRow]
    skipped: int
    message: str = ""


def list_platforms() -> list[dict]:
    return list(PLATFORM_META)


def decode_bytes(payload: bytes) -> str:
    for encoding in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            return payload.decode(encoding)
        except UnicodeDecodeError:
            continue
    return payload.decode("utf-8", errors="replace")


def _score_header(cells: list[str]) -> int:
    text = set(cells)
    score = 0
    if "交易时间" in text:
        score += 3
    for hint in HEADER_HINTS:
        if hint in text:
            score += 1
    return score


def _split_csv(text: str) -> list[list[str]]:
    sample = text[:4000]
    delimiter = "\t" if sample.count("\t") > sample.count(",") else ","
    reader = csv.reader(StringIO(text), delimiter=delimiter)
    return [[clean_cell(cell) for cell in row] for row in reader if any(clean_cell(cell) for cell in row)]


def _read_xlsx(payload: bytes) -> list[list[str]]:
    from io import BytesIO

    workbook = load_workbook(BytesIO(payload), read_only=True, data_only=True)
    sheet = workbook.active
    rows: list[list[str]] = []
    for raw in sheet.iter_rows(values_only=True):
        cells = [clean_cell(cell) for cell in raw]
        if any(cells):
            rows.append(cells)
    workbook.close()
    return rows


def load_table(filename: str, payload: bytes) -> list[list[str]]:
    suffix = Path(filename).suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        return _read_xlsx(payload)
    return _split_csv(decode_bytes(payload))


def find_header(table: list[list[str]]) -> tuple[list[str], list[list[str]]]:
    best_index = -1
    best_score = 0
    for index, row in enumerate(table[:40]):
        score = _score_header(row)
        if score > best_score:
            best_score = score
            best_index = index
    if best_index < 0 or best_score < 4:
        raise ValueError("找不到账单表头，确认是支付宝 / 微信 / 京东导出文件。")
    columns = table[best_index]
    body = [row for row in table[best_index + 1 :] if any(row)]
    return columns, body


def pick_parser(columns: list[str], source_hint: str = "") -> Parser | None:
    if source_hint:
        for parser in IMPLEMENTED:
            if parser.key == source_hint:
                if parser.match(columns):
                    return parser
                raise ValueError(f"文件列和{parser.label}对不上，请不要手选错平台。")
        raise ValueError("这个平台第一版还不能自动解析。")
    for parser in IMPLEMENTED:
        if parser.match(columns):
            return parser
    return None


def detect_and_parse(filename: str, payload: bytes, source_hint: str = "") -> ParseResult:
    table = load_table(filename, payload)
    columns, body = find_header(table)
    parser = pick_parser(columns, source_hint=source_hint)
    if parser is None:
        return ParseResult(
            source=None,
            label="未识别",
            columns=columns,
            rows=[],
            skipped=len(body),
            message="无法自动识别平台。第一版支持支付宝、微信、京东；抖音 / 美团 / 银行卡还不能解析。",
        )
    rows = parser.parse(columns, body)
    skipped = max(0, len(body) - len(rows))
    return ParseResult(
        source=parser.key,
        label=parser.label,
        columns=columns,
        rows=rows,
        skipped=skipped,
    )
