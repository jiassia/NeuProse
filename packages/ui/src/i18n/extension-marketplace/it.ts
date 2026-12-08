import type zh from './zh'

export default {
  title: 'Marketplace',
  all: 'Tutti',
  official: 'Ufficiale',
  community: 'Community',
  search: 'Cerca Skill, server MCP o editori',
  submit: 'Invia un’estensione',
  source: 'Vedi origine',
  install: 'Installa',
  installed: 'Installata',
  manage: 'Gestisci',
  offline: 'È visualizzata la copia disponibile del catalogo.',
  empty: 'Nessuna estensione corrispondente.',
  tokenRequired: 'Aggiungi un token nelle impostazioni MCP prima di connetterti.',
  loading: 'Caricamento del marketplace…',
  failed: 'Operazione non riuscita.',
  refresh: 'Aggiorna',
} satisfies Record<keyof typeof zh, string>
