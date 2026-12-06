import type zh from './zh'

const labels = {
  crashed: "Редактор на этой вкладке неожиданно остановился",
  loadFailed: "Не удалось загрузить вкладку",
  stalled: "Вкладка загружается дольше обычного",
  hint: "Обычно помогает перезагрузка.",
  stalledHint: "Можно подождать или перезагрузить.",
  reload: "Перезагрузить",
  close: "Закрыть вкладку",
} satisfies Record<keyof typeof zh, string>

export default labels
