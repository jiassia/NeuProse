import type zh from './zh'

export default {
  title: 'Каталог',
  all: 'Все',
  official: 'Официальные',
  community: 'Сообщество',
  search: 'Поиск Skills, серверов MCP или издателей',
  submit: 'Предложить расширение',
  source: 'Открыть источник',
  install: 'Установить',
  installed: 'Установлено',
  manage: 'Управлять',
  offline: 'Показана доступная копия каталога.',
  empty: 'Подходящих расширений нет.',
  tokenRequired: 'Перед подключением добавьте токен в настройках MCP.',
  loading: 'Загрузка каталога…',
  failed: 'Не удалось выполнить действие.',
  refresh: 'Обновить',
} satisfies Record<keyof typeof zh, string>
