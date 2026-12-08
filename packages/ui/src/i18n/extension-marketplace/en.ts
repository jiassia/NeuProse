import type zh from './zh'

export default {
  title: 'Marketplace',
  all: 'All',
  official: 'Official',
  community: 'Community',
  search: 'Search skills, MCP servers, or publishers',
  submit: 'Submit an extension',
  source: 'View source',
  install: 'Install',
  installed: 'Installed',
  manage: 'Manage',
  offline: 'Showing the available copy of the catalog.',
  empty: 'No matching extensions.',
  tokenRequired: 'Add an authentication token in MCP settings before connecting.',
  loading: 'Loading the marketplace…',
  failed: 'The marketplace action failed.',
  refresh: 'Refresh',
} satisfies Record<keyof typeof zh, string>
