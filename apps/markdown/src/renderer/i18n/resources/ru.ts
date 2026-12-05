import type zh from './zh'

export default {
  check: "Проверить ресурсы",
  missing: "Файл отсутствует",
  unchecked: "Не проверено",
  missingAnchor: "Якорь заголовка не найден",
  diagramError: "Ошибка отрисовки диаграммы",
  checked: "Проверено",
  partial: "Проверена только часть документа",
  busy: "Проверка…",
} satisfies Record<keyof typeof zh, string>
