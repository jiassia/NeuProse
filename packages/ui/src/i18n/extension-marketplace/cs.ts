import type zh from './zh'

export default {
  title: 'Katalog',
  all: 'Vše',
  official: 'Oficiální',
  community: 'Komunita',
  search: 'Hledat Skills, servery MCP nebo vydavatele',
  submit: 'Odeslat rozšíření',
  source: 'Zobrazit zdroj',
  install: 'Nainstalovat',
  installed: 'Nainstalováno',
  manage: 'Spravovat',
  offline: 'Zobrazuje se dostupná kopie katalogu.',
  empty: 'Žádná odpovídající rozšíření.',
  tokenRequired: 'Před připojením přidejte token v nastavení MCP.',
  loading: 'Načítání katalogu…',
  failed: 'Operace se nezdařila.',
  refresh: 'Obnovit',
} satisfies Record<keyof typeof zh, string>
