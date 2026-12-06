import type zh from './zh'

const labels = {
  crashed: "L'éditeur de cet onglet s'est arrêté de façon inattendue",
  loadFailed: "Cet onglet n'a pas pu se charger",
  stalled: "Cet onglet met plus de temps que prévu à se charger",
  hint: "Un rechargement règle généralement le problème.",
  stalledHint: "Vous pouvez patienter ou recharger.",
  reload: "Recharger",
  close: "Fermer l'onglet",
} satisfies Record<keyof typeof zh, string>

export default labels
