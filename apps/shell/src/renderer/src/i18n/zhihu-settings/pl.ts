import type zh from './zh'

const labels = {
  section: "Wiedza zewnętrzna",
  enable: "Włącz Zhihu",
  keyLink: "Uzyskaj klucz dostępu",
  docsLink: "Oficjalna dokumentacja",
  testHint: "Sprawdzenie limitu jest bezpłatne. Wyszukiwanie i inne żądania mogą być płatne.",
  draftTest: "Sprawdź wprowadzony klucz",
  savedTest: "Sprawdź zapisane dane logowania",
  sessionStorage: "Tylko na tę sesję. Po ponownym uruchomieniu wprowadź klucz ponownie.",
  systemStorage: "Zaszyfrowano przez system",
  refreshQuota: "Odśwież limit",
  quota: "Dzisiejszy bezpłatny limit",
  unknown: "Nieznany",
  off: "Wyłączone",
  pending: "Niezweryfikowane",
  connected: "Połączone",
  unavailable: "Niedostępne",
  restricted: "Brak uprawnień",
  exhausted: "Limit wykorzystany",
  unsupported: "Brak w tej wersji",
  clockHint: "Sprawdź klucz dostępu i zegar systemowy.",
  search: "Wyszukiwanie Zhihu",
  answers: "Fragmenty odpowiedzi",
  questions: "Pytania według tematu",
  webSearch: "Wyszukiwanie w sieci",
  hotList: "Trendy Zhihu",
  creator: "Moje treści i komentarze",
  zhida: "Zhihu Zhida",
  connection: "Połączenie",
} satisfies Record<keyof typeof zh, string>

export default labels
