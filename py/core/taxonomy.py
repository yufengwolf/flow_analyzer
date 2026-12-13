from __future__ import annotations

import json
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

# 种子数据单源位置：monorepo 根 seeds/
# 从 py/core/taxonomy.py 往上三层：py → flow-analyzer → flow-analyzer/seeds
SEED = Path(__file__).resolve().parent.parent.parent / "seeds"


def _seed_path(name: str) -> Path:
    return SEED / name


@lru_cache(maxsize=1)
def _load_json(path: Path) -> dict | list:
    with path.open(encoding="utf-8") as f:
        return json.load(f)


# 固定一级分类（7个，禁止新增/删除；从根 seeds/categories.json 动态加载）
FIXED_PRIMARIES: list[str] = _load_json(_seed_path("categories.json"))  # type: ignore[assignment]

# 固定二级分类：一级 -> [二级列表]（从根 seeds/subcategories.json 动态加载）
_subcats_json: dict[str, dict[str, list[str]]] = _load_json(_seed_path("subcategories.json"))  # type: ignore[assignment]
FIXED_SUBCATEGORIES: dict[str, list[str]] = {
    primary: list(secondaries.keys()) if isinstance(secondaries, dict) else []
    for primary, secondaries in _subcats_json.items()
}
# 「其他」无二级 —— 如果 JSON 里 "其他" 存的是列表（关键词兜底），补空二级
FIXED_SUBCATEGORIES.setdefault("其他", [])

# 兜底二级：一级 -> 其他X（「其他」和「资债杂项」不设兜底二级，未命中直接进「其他」）
FALLBACK_SECONDARY = {
    "收入所得": "其他收入",
    "衣食消费": "其他衣食",
    "生活缴费": "其他生活缴费",
    "交通出行": "其他交通",
    "教育医疗": "其他教育医疗",
}

# 全局兜底（未命中任何关键词时）
FALLBACK_TAXONOMY = ("其他", "")

# 合法 一级/二级 组合路径集合（用于校验关键词归属）
VALID_PATHS = {f"{p}/{s}" for p, subs in FIXED_SUBCATEGORIES.items() for s in subs}

# 关键词行允许的全部 path（含「其他」平路径）
VALID_KEYWORD_PATHS = VALID_PATHS | {"其他"}

# 旧分类名 -> 新分类名（历史数据库迁移用；全新库不触发）
CATEGORY_RENAMES: dict[str, str] = {"居住开销": "生活缴费", "文教医疗": "教育医疗"}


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


def _read_lines(path: Path) -> list[str]:
    """兼容旧 txt —— 根 seeds/ 下都是 JSON，core/seed/ 下可能有 txt 备份。"""
    if path.suffix == ".json":
        data = _load_json(path)
        if isinstance(data, list):
            return [str(x) for x in data]
        return []
    if not path.exists():
        return []
    lines = []
    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        lines.append(line)
    return lines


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
def load_subcategories() -> dict[str, list[tuple[str, list[str]]]]:
    """读 subcategories.json，返回 一级 -> [(二级, [关键词])]。

    「其他」是平路径（无二级），如果 JSON 里 "其他" 存的是关键词列表，对应 ("", [关键词])。
    """
    grouped: dict[str, list[tuple[str, list[str]]]] = {}
    data = _load_json(_seed_path("subcategories.json"))
    if not isinstance(data, dict):
        return grouped
    for primary, value in data.items():
        if isinstance(value, dict):
            for secondary, keywords in value.items():
                grouped.setdefault(primary, []).append((secondary, list(keywords)))
        elif isinstance(value, list):
            # 「其他」平路径：直接给关键词列表
            grouped.setdefault(primary, []).append(("", value))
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
    """扫全部二级关键词（taxonomy = [(path, [(word, origin)])]),返回命中列表。"""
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


def pick_taxonomy(
    text: str,
    taxonomy: list[tuple[str, list[tuple[str, str]]]],
    mapped_primary: str = "",
    channel_default: str = "",
) -> tuple[str, str]:
    """单层扫描：最长关键词命中决定 (一级, 二级)；未命中走兜底。"""
    hits = collect_taxonomy_hits(text, taxonomy, load_channels())
    hit = best_taxonomy_hit(hits)
    if hit:
        return (hit.primary, hit.secondary)
    # 关键词没命中：用平台原分类兜底到一级，二级取该一级的「其他X」
    primary = mapped_primary or channel_default
    if primary and primary in FALLBACK_SECONDARY:
        return (primary, FALLBACK_SECONDARY[primary])
    return FALLBACK_TAXONOMY
