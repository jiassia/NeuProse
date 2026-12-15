import { useEffect, useState } from 'react'
import { Download, ExternalLink, Package, Plug, RefreshCw } from 'lucide-react'
import { Dropdown } from '../dropdown'
import type { Lang } from '@neuprose/i18n'
import type {
  MarketplaceItem,
  MarketplaceListing,
} from '../../../agent-runtime/src/extension-contracts'
import { marketplaceLabels } from '../i18n/strings-extension-marketplace'
import type { AgentExtensionsUiBridge } from './AiV3ExtensionsManager'

type Filter = 'all' | 'skill' | 'mcp' | 'official' | 'community'

export function AiV3Marketplace({
  bridge,
  lang,
  busy,
  panelId,
  onInstall,
  onManage,
}: {
  bridge: AgentExtensionsUiBridge | undefined
  lang: Lang
  busy: boolean
  panelId: string
  onInstall(item: MarketplaceItem): Promise<boolean>
  onManage(kind: MarketplaceItem['kind']): void
}) {
  const l = marketplaceLabels[lang]
  const [search, setSearch] = useState('')
  const [filter, setFilter] = useState<Filter>('all')
  const [listing, setListing] = useState<MarketplaceListing | null>(null)
  const [refresh, setRefresh] = useState(0)
  const [loading, setLoading] = useState(true)
  const [failed, setFailed] = useState(false)

  useEffect(() => {
    if (!bridge) return
    let current = true
    setLoading(true)
    setFailed(false)
    void bridge
      .invoke({ type: 'marketplace-list', refresh: refresh > 0 })
      .then((reply) => {
        if (!reply.ok) throw new Error(reply.error.code)
        const result = reply.value as MarketplaceListing
        if (!Array.isArray(result?.items) || typeof result.offline !== 'boolean') throw new Error()
        if (current) setListing(result)
      })
      .catch(() => {
        if (current) setFailed(true)
      })
      .finally(() => {
        if (current) setLoading(false)
      })
    return () => {
      current = false
    }
  }, [bridge, refresh])

  const open = async (id?: string) => {
    if (!bridge) return
    setFailed(false)
    try {
      const reply = await bridge.invoke({ type: 'marketplace-open', ...(id ? { id } : {}) })
      if (!reply.ok) throw new Error(reply.error.code)
    } catch {
      setFailed(true)
    }
  }

  const query = search.trim().toLocaleLowerCase()
  const items =
    listing?.items
      .filter((item) => {
        if (filter === 'official' && !item.official) return false
        if (filter === 'community' && item.official) return false
        if ((filter === 'skill' || filter === 'mcp') && item.kind !== filter) return false
        const translations = Object.values(item.localizations ?? {})
        return [
          item.name,
          item.description,
          item.publisher,
          item.id,
          ...translations.flatMap(({ name, description }) => [name, description]),
        ].some((value) => value.toLocaleLowerCase().includes(query))
      })
      .map((item) => ({ ...item, ...item.localizations?.[lang] })) ?? []
  const disabled = !bridge || busy || loading

  return (
    <div
      role="tabpanel"
      id={panelId}
      aria-labelledby={`${panelId}-tab`}
      aria-busy={!!bridge && loading}
    >
      <div className="ai-v3-extensions-toolbar ai-v3-marketplace-toolbar">
        <input
          type="search"
          placeholder={l.search}
          aria-label={l.search}
          value={search}
          onChange={(event) => setSearch(event.target.value)}
        />
        <Dropdown<Filter> ariaLabel={l.title} value={filter} onPick={setFilter} showCheck
          options={[
            { value: 'all', label: l.all },
            { value: 'skill', label: 'Skills' },
            { value: 'mcp', label: 'MCP' },
            { value: 'official', label: l.official },
            { value: 'community', label: l.community },
          ]}
        />
        <button
          type="button"
          aria-label={l.refresh}
          title={l.refresh}
          disabled={disabled}
          onClick={() => setRefresh((value) => value + 1)}
        >
          <RefreshCw size={14} aria-hidden />
        </button>
        <button type="button" disabled={!bridge} onClick={() => void open()}>
          <ExternalLink size={14} aria-hidden />
          {l.submit}
        </button>
      </div>
      {bridge && loading && <p role="status">{l.loading}</p>}
      {failed && (
        <p role="alert" className="ai-v3-extensions-error">
          {l.failed}
        </p>
      )}
      {listing?.offline && (
        <p role="status" className="ai-v3-extensions-notice">
          {l.offline}
        </p>
      )}
      {!loading && listing && !items.length && <p role="status">{l.empty}</p>}
      <ul className="ai-v3-extensions-list ai-v3-marketplace-list">
        {items.map((item) => (
          <li key={item.id}>
            <div className="ai-v3-extensions-title-wrap">
              {item.kind === 'skill' ? (
                <Package size={17} aria-hidden />
              ) : (
                <Plug size={17} aria-hidden />
              )}
              <h3>{item.name}</h3>
              <span className="ai-v3-extensions-badge">
                {item.kind === 'skill' ? 'Skill' : 'MCP'}
              </span>
              <span className="ai-v3-extensions-badge">
                {item.official ? l.official : l.community}
              </span>
            </div>
            <p className="ai-v3-extensions-meta">
              {item.publisher} · {item.version}
            </p>
            <p className="ai-v3-extensions-desc">{item.description}</p>
            {item.endpoint && (
              <p className="ai-v3-extensions-meta">
                <code>{item.endpoint}</code>
              </p>
            )}
            {item.requiresToken && <p className="ai-v3-extensions-hint">{l.tokenRequired}</p>}
            <div className="ai-v3-marketplace-actions">
              <button
                type="button"
                disabled={!bridge}
                onClick={() => void open(item.id)}
                aria-label={`${l.source} · ${item.name}`}
              >
                <ExternalLink size={14} aria-hidden />
                {l.source}
              </button>
              {item.installed ? (
                <>
                  <span className="ai-v3-extensions-badge">{l.installed}</span>
                  <button
                    type="button"
                    onClick={() => onManage(item.kind)}
                    aria-label={`${l.manage} · ${item.name}`}
                  >
                    {l.manage}
                  </button>
                </>
              ) : (
                <button
                  type="button"
                  className="ai-v3-extensions-primary"
                  disabled={disabled}
                  aria-label={`${l.install} · ${item.name}`}
                  onClick={async () => {
                    if (await onInstall(item)) {
                      setListing(
                        (value) =>
                          value && {
                            ...value,
                            items: value.items.map((entry) =>
                              entry.id === item.id ? { ...entry, installed: true } : entry,
                            ),
                          },
                      )
                    }
                  }}
                >
                  <Download size={14} aria-hidden />
                  {l.install}
                </button>
              )}
            </div>
          </li>
        ))}
      </ul>
    </div>
  )
}
