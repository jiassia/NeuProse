import type zh from './zh'

export default {
  title: 'Katalog',
  all: 'Wszystkie',
  official: 'Oficjalne',
  community: 'Społeczność',
  search: 'Szukaj Skills, serwerów MCP lub wydawców',
  submit: 'Zgłoś rozszerzenie',
  source: 'Zobacz źródło',
  install: 'Zainstaluj',
  installed: 'Zainstalowano',
  manage: 'Zarządzaj',
  offline: 'Wyświetlana jest dostępna kopia katalogu.',
  empty: 'Brak pasujących rozszerzeń.',
  tokenRequired: 'Przed połączeniem dodaj token w ustawieniach MCP.',
  loading: 'Wczytywanie katalogu…',
  failed: 'Operacja nie powiodła się.',
  refresh: 'Odśwież',
} satisfies Record<keyof typeof zh, string>
