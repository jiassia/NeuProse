import type zh from './zh'

const labels = {
  heading: "Commenti sui tuoi lavori pubblicati",
  description: "I commenti provengono dal lavoro selezionato dell’account a cui appartiene il segreto di accesso. Puoi aggiungerli come riferimento alla bozza.",
  list: "Leggi i miei lavori",
  comments: "Leggi i commenti",
  clear: "Revoca accesso",
  partial: "La piattaforma non ha fornito una pagina successiva valida.",
  emptyWorks: "Nessun lavoro idoneo restituito.",
  emptyComments: "Nessun commento in questa pagina.",
} satisfies Record<keyof typeof zh, string>

export default labels
