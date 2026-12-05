import type zh from './zh'

const labels = {
  heading: "Feedback zu eigenen Veröffentlichungen",
  description: "Die Kommentare stammen aus dem ausgewählten Werk des Kontos, dem der Zugriffsschlüssel gehört. Sie können als Referenz für diesen Entwurf dienen.",
  list: "Eigene Werke abrufen",
  comments: "Kommentare abrufen",
  clear: "Zugriff widerrufen",
  partial: "Die Plattform lieferte keine nutzbare Folgeseite.",
  emptyWorks: "Keine passenden Veröffentlichungen gefunden.",
  emptyComments: "Keine Kommentare auf dieser Seite.",
} satisfies Record<keyof typeof zh, string>

export default labels
