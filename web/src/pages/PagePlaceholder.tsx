export default function PagePlaceholder({ title }: { title: string }) {
  return (
    <div className="p-6">
      <h1 className="text-2xl font-bold text-ink mb-4">{title}</h1>
      <div className="card">
        <p className="text-muted">页面搭建中，coming soon…</p>
      </div>
    </div>
  )
}
