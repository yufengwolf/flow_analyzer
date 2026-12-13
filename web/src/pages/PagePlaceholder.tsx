import { useI18n } from '@/i18n'
export default function PagePlaceholder({ title }: { title: string }) {
  const { t } = useI18n()
  return (
    <div className="px-[5%] py-6">
      <h1 className="text-2xl font-bold text-ink mb-4">{title}</h1>
      <div className="card">
        <p className="text-muted">{t("页面搭建中，coming soon…")}</p>
      </div>
    </div>
  )
}
