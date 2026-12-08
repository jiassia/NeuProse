import type zh from './zh'

export default {
  title: 'Catalogue',
  all: 'Tout',
  official: 'Officiel',
  community: 'Communauté',
  search: 'Rechercher des Skills, des serveurs MCP ou des éditeurs',
  submit: 'Soumettre une extension',
  source: 'Voir la source',
  install: 'Installer',
  installed: 'Installé',
  manage: 'Gérer',
  offline: 'Affichage de la copie disponible du catalogue.',
  empty: 'Aucune extension correspondante.',
  tokenRequired: 'Ajoutez un jeton dans les paramètres MCP avant de vous connecter.',
  loading: 'Chargement du catalogue…',
  failed: 'L’opération a échoué.',
  refresh: 'Actualiser',
} satisfies Record<keyof typeof zh, string>
