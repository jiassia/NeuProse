import type zh from './zh'

export default {
  title: 'Mercado',
  all: 'Todo',
  official: 'Oficial',
  community: 'Comunidad',
  search: 'Buscar Skills, servidores MCP o editores',
  submit: 'Enviar una extensión',
  source: 'Ver origen',
  install: 'Instalar',
  installed: 'Instalada',
  manage: 'Gestionar',
  offline: 'Se muestra la copia disponible del catálogo.',
  empty: 'No hay extensiones que coincidan.',
  tokenRequired: 'Añade un token en los ajustes de MCP antes de conectarte.',
  loading: 'Cargando el mercado…',
  failed: 'La operación ha fallado.',
  refresh: 'Actualizar',
} satisfies Record<keyof typeof zh, string>
