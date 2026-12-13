// 分类体系常量
// 一级分类存在 DB categories 表；二级存在 DB subcategories 表；「未分类」为隐式保留桶，不入表。
export const UNCATEGORIZED = '未分类'
export const RESERVED_SECONDARY = '未分类'
// 未命中任何关键词时兜底的一级分类（存在时才会用）
// 用户定案：先按关键词匹配具体分类，匹配不上一律归「日常购物」，不再落「其他」
export const FALLBACK_PRIMARY = '日常购物'
