export function formatAmount(v: number | string, withSign = false): string {
  const n = typeof v === 'string' ? parseFloat(v) : v
  if (Number.isNaN(n)) return '0.00'
  const fixed = n.toFixed(2)
  if (withSign && n > 0) return `+${fixed}`
  return fixed
}

export function formatDateTime(s: string): string {
  return s?.replace('T', ' ').slice(0, 19) ?? ''
}

export function formatDate(s: string): string {
  return s?.slice(0, 10) ?? ''
}

/** 三大类资金方向：收入 / 支出 / 不计收支（退款与去重等角色见流水页备注标记） */
export function formatDirection(d: string): string {
  switch (d) {
    case 'expense': return '支出'
    case 'income': return '收入'
    case 'neutral': return '不计收支'
    default: return d
  }
}

export function directionColor(d: string): string {
  switch (d) {
    case 'expense': return 'text-accent2'
    case 'income': return 'text-accent'
    case 'neutral': return 'text-muted'
    default: return 'text-ink'
  }
}
