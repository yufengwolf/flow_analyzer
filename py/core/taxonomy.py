from __future__ import annotations

import json
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

# 种子数据单源位置：monorepo 根 seeds/
# 从 py/core/taxonomy.py 往上三层：py → flow-analyzer → flow-analyzer/seeds
SEED = Path(__file__).resolve().parent.parent.parent / "seeds"

# 保留字：一级分类缺失时的兜底桶名；也是每个一级下隐式的二级桶名
UNCATEGORIZED = "未分类"
RESERVED_SECONDARY = UNCATEGORIZED
# 未命中任何关键词时兜底的一级分类（存在时才会用）
FALLBACK_PRIMARY = "其他"


def _seed_path(name: str) -> Path:
    return SEED / name


@lru_cache(maxsize=1)
def _load_json(path: Path) -> dict | list:
    with path.open(encoding="utf-8") as f:
        return json.load(f)


@dataclass(frozen=True)
class KeywordHit:
    path: str  # "一级/二级"
    word: str
    origin: str
    length: int

    @property
    def primary(self) -> str:
        return self.path.split("/", 1)[0] if "/" in self.path else self.path

    @property
    def secondary(self) -> str:
        return self.path.split("/", 1)[1] if "/" in self.path else ""

    def score(self) -> tuple[int, int]:
        bonus = 2 if self.origin == "user" else 0
        return (self.length + bonus, self.length)


@lru_cache(maxsize=1)
def load_channels() -> set[str]:
    data = _load_json(_seed_path("channels.json"))
    return set(data) if isinstance(data, list) else set()


@lru_cache(maxsize=1)
def load_platform_map() -> dict[tuple[str, str], str]:
    data = _load_json(_seed_path("platform_map.json"))
    mapping: dict[tuple[str, str], str] = {}
    if isinstance(data, dict):
        for source, raw_map in data.items():
            if isinstance(raw_map, dict):
                for raw, category in raw_map.items():
                    mapping[(source, raw)] = category
    return mapping


@lru_cache(maxsize=1)
def load_keywords() -> dict[str, dict[str, list[str]]]:
    """读 keywords.json：一级 -> 二级 -> 关键词列表。

    默认关键词都放在「未分类」下；用户可自行新建二级并把词挪进去。
    """
    data = _load_json(_seed_path("keywords.json"))
    grouped: dict[str, dict[str, list[str]]] = {}
    if not isinstance(data, dict):
        return grouped
    for primary, secondaries in data.items():
        if isinstance(secondaries, list):
            # 简化写法：一级 -> [词]，等价于全部放在「未分类」
            grouped[str(primary)] = {
                RESERVED_SECONDARY: [str(word) for word in secondaries]
            }
            continue
        if not isinstance(secondaries, dict):
            continue
        grouped[str(primary)] = {
            str(name or RESERVED_SECONDARY): [str(word) for word in words]
            for name, words in secondaries.items()
            if isinstance(words, list)
        }
    return grouped


CHANNEL_FALLBACKS = {
    "拼多多": "衣食消费",
    "淘宝闪购": "衣食消费",
    "淘宝": "衣食消费",
    "天猫": "衣食消费",
    "闲鱼": "资债杂项",
    "京东商城": "衣食消费",
    "京东": "衣食消费",
    "美团": "衣食消费",
    "饿了么": "衣食消费",
    "大众点评": "衣食消费",
}


def infer_channel_default(text: str) -> str:
    best = ""
    best_len = 0
    for name, category in CHANNEL_FALLBACKS.items():
        if name and name in text and len(name) >= best_len:
            best = category
            best_len = len(name)
    return best


def map_platform_category(source: str, raw_category: str) -> str:
    raw = (raw_category or "").strip()
    if not source or not raw:
        return ""
    return load_platform_map().get((source, raw), "")


def keyword_text(counterparty: str, description: str, extra: str = "") -> str:
    return f"{counterparty}_{description}_{extra}"


def collect_taxonomy_hits(
    text: str,
    taxonomy: list[tuple[str, list[tuple[str, str]]]],
    channels: set[str],
) -> list[KeywordHit]:
    """扫全部关键词（taxonomy = [(path, [(word, origin)])])，返回命中列表。"""
    hits: list[KeywordHit] = []
    for path, words in taxonomy:
        for word, origin in words:
            if not word or word in channels:
                continue
            if word in text:
                hits.append(
                    KeywordHit(path=path, word=word, origin=origin or "system", length=len(word))
                )
    return hits


def best_taxonomy_hit(hits: list[KeywordHit]) -> KeywordHit | None:
    if not hits:
        return None
    return max(hits, key=lambda item: item.score())


def _fallback(categories: set[str]) -> tuple[str, str]:
    """未命中兜底：有「其他」一级就归到 其他/未分类，否则退回保留值「未分类」。"""
    if FALLBACK_PRIMARY in categories:
        return (FALLBACK_PRIMARY, RESERVED_SECONDARY)
    return (UNCATEGORIZED, "")


def _valid(primary: str, secondary: str, categories: set[str]) -> tuple[str, str]:
    """校验一级是否存在；二级缺省落到该一级的「未分类」桶。"""
    if not primary or primary not in categories:
        return _fallback(categories)
    return (primary, secondary or RESERVED_SECONDARY)


def pick_taxonomy(
    text: str,
    taxonomy: list[tuple[str, list[tuple[str, str]]]],
    categories: set[str],
    mapped_primary: str = "",
    channel_default: str = "",
) -> tuple[str, str]:
    """单层扫描：最长关键词命中决定 (一级, 二级)；未命中走一级 + 未分类。"""
    hits = collect_taxonomy_hits(text, taxonomy, load_channels())
    hit = best_taxonomy_hit(hits)
    if hit:
        return _valid(hit.primary, hit.secondary, categories)
    primary = mapped_primary or channel_default
    if primary:
        return _valid(primary, RESERVED_SECONDARY, categories)
    return _fallback(categories)
