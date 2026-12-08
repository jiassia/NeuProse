import type zh from './zh'

export default {
  title: 'Loja',
  all: 'Todos',
  official: 'Oficial',
  community: 'Comunidade',
  search: 'Pesquisar Skills, servidores MCP ou editores',
  submit: 'Enviar uma extensão',
  source: 'Ver origem',
  install: 'Instalar',
  installed: 'Instalada',
  manage: 'Gerir',
  offline: 'A mostrar a cópia disponível do catálogo.',
  empty: 'Nenhuma extensão correspondente.',
  tokenRequired: 'Adicione um token nas definições de MCP antes de ligar.',
  loading: 'A carregar a loja…',
  failed: 'A operação falhou.',
  refresh: 'Atualizar',
} satisfies Record<keyof typeof zh, string>
