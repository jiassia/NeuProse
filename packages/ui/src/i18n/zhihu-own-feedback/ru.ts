import type zh from './zh'

const labels = {
  heading: "Отзывы о ваших публикациях",
  description: "Комментарии относятся к выбранной публикации аккаунта, которому принадлежит ключ доступа. Их можно добавить как справочный материал к черновику.",
  list: "Мои публикации",
  comments: "Читать комментарии",
  clear: "Отозвать доступ",
  partial: "Платформа не предоставила следующую страницу.",
  emptyWorks: "Нет подходящих публикаций.",
  emptyComments: "На этой странице нет комментариев.",
} satisfies Record<keyof typeof zh, string>

export default labels
