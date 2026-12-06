import type zh from './zh'

const labels = {
  section: "Внешние источники знаний",
  enable: "Включить Zhihu",
  keyLink: "Получить ключ доступа",
  docsLink: "Официальная документация",
  testHint: "Проверка квоты бесплатна. Поиск и другие запросы могут быть платными.",
  draftTest: "Проверить введённый ключ",
  savedTest: "Проверить сохранённый ключ",
  sessionStorage: "Только на время сеанса. После перезапуска введите ключ снова.",
  systemStorage: "Зашифровано системой",
  refreshQuota: "Обновить квоту",
  quota: "Бесплатная квота на сегодня",
  unknown: "Неизвестно",
  off: "Отключено",
  pending: "Не проверено",
  connected: "Подключено",
  unavailable: "Недоступно",
  restricted: "Нет доступа",
  exhausted: "Квота исчерпана",
  unsupported: "Нет в этой версии",
  clockHint: "Проверьте ключ доступа и системное время.",
  search: "Поиск Zhihu",
  answers: "Выдержки из ответов",
  questions: "Вопросы по теме",
  webSearch: "Веб-поиск",
  hotList: "Популярное в Zhihu",
  creator: "Мои материалы и комментарии",
  zhida: "Zhihu Zhida",
  connection: "Подключение",
} satisfies Record<keyof typeof zh, string>

export default labels
