import type zh from './zh'

const labels = {
  heading: "Avis sur vos publications",
  description: "Les commentaires proviennent de la publication choisie du compte qui détient le secret d’accès. Vous pouvez les joindre à ce brouillon.",
  list: "Lire mes publications",
  comments: "Lire les commentaires",
  clear: "Révoquer l’accès",
  partial: "La plateforme n’a pas fourni de page suivante utilisable.",
  emptyWorks: "Aucune publication admissible.",
  emptyComments: "Aucun commentaire sur cette page.",
} satisfies Record<keyof typeof zh, string>

export default labels
