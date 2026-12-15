import { useEffect, useState } from 'react'
import { Home } from './Home'
import { TabBar } from './TabBar'
import { TabRecoveryPanel } from './TabRecoveryPanel'
import type { TabSummary } from '../../shared/tabs-api'

export function AppFrame() {
  const [activeTab, setActiveTab] = useState<TabSummary | null>(null)
  useEffect(() => {
    const applyTabs = (tabs: Awaited<ReturnType<typeof window.aiOfficeTabs.list>>) => {
      setActiveTab(tabs.find((tab) => tab.active) ?? null)
    }
    void window.aiOfficeTabs.list().then(applyTabs)
    return window.aiOfficeTabs.onChanged(applyTabs)
  }, [])
  const homeActive = !activeTab || activeTab.kind === 'home'
  return (
    <div className="app-frame">
      <TabBar />
      {/* docs/sheets tabs render as WebContentsView children of this window, positioned
       * by the main process to cover this area — only Home paints its own content here.
       * When an editor view crashed or never loaded, main hides it and we show recovery. */}
      <div className="app-frame-content" data-home-active={homeActive} style={{ visibility: homeActive ? 'visible' : 'hidden' }}>
        <Home />
        {activeTab && !homeActive && activeTab.failure ? (
          <TabRecoveryPanel tabId={activeTab.id} failure={activeTab.failure} />
        ) : null}
      </div>
    </div>
  )
}
