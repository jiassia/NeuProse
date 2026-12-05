import type zh from './zh'

export default {
  check: "Vérifier les ressources",
  missing: "Fichier manquant",
  unchecked: "Non vérifié",
  missingAnchor: "Ancre de titre introuvable",
  diagramError: "Échec du rendu du diagramme",
  checked: "Vérifié",
  partial: "Vérification partielle",
  busy: "Vérification…",
} satisfies Record<keyof typeof zh, string>
