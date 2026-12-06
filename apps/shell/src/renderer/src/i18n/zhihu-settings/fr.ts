import type zh from './zh'

const labels = {
  section: "Connaissances externes",
  enable: "Activer Zhihu",
  keyLink: "Obtenir un secret d’accès",
  docsLink: "Documentation officielle",
  testHint: "Vérifier le quota est gratuit. Des frais peuvent s’appliquer aux recherches et autres requêtes.",
  draftTest: "Tester le secret saisi",
  savedTest: "Tester l’identifiant enregistré",
  sessionStorage: "Pour cette session seulement. Ressaisissez le secret après redémarrage.",
  systemStorage: "Chiffré par le système",
  refreshQuota: "Actualiser le quota",
  quota: "Quota gratuit du jour",
  unknown: "Inconnu",
  off: "Désactivé",
  pending: "Non vérifié",
  connected: "Connecté",
  unavailable: "Indisponible",
  restricted: "Accès refusé",
  exhausted: "Quota épuisé",
  unsupported: "Indisponible dans cette version",
  clockHint: "Vérifiez le secret d’accès et l’heure du système.",
  search: "Recherche Zhihu",
  answers: "Extraits de réponses",
  questions: "Questions par thème",
  webSearch: "Recherche web",
  hotList: "Tendances Zhihu",
  creator: "Mes contenus et commentaires",
  zhida: "Zhihu Zhida",
  connection: "Connexion",
} satisfies Record<keyof typeof zh, string>

export default labels
