import type zh from './zh'

export default {
  title: 'Marktplatz',
  all: 'Alle',
  official: 'Offiziell',
  community: 'Community',
  search: 'Skills, MCP-Server oder Anbieter suchen',
  submit: 'Erweiterung einreichen',
  source: 'Quelle ansehen',
  install: 'Installieren',
  installed: 'Installiert',
  manage: 'Verwalten',
  offline: 'Die verfügbare Kopie des Katalogs wird angezeigt.',
  empty: 'Keine passenden Erweiterungen.',
  tokenRequired: 'Vor der Verbindung in den MCP-Einstellungen ein Token hinzufügen.',
  loading: 'Marktplatz wird geladen…',
  failed: 'Die Aktion ist fehlgeschlagen.',
  refresh: 'Aktualisieren',
} satisfies Record<keyof typeof zh, string>
