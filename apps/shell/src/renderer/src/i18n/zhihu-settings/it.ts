import type zh from './zh'

const labels = {
  section: "Conoscenze esterne",
  enable: "Attiva Zhihu",
  keyLink: "Ottieni un segreto di accesso",
  docsLink: "Documentazione ufficiale",
  testHint: "Controllare la quota è gratuito. Le ricerche e altre richieste possono essere a pagamento.",
  draftTest: "Prova il segreto inserito",
  savedTest: "Prova la credenziale salvata",
  sessionStorage: "Solo per questa sessione. Reinserisci il segreto dopo il riavvio.",
  systemStorage: "Cifrato dal sistema",
  refreshQuota: "Aggiorna quota",
  quota: "Quota gratuita di oggi",
  unknown: "Sconosciuto",
  off: "Disattivato",
  pending: "Non verificato",
  connected: "Connesso",
  unavailable: "Non disponibile",
  restricted: "Permesso negato",
  exhausted: "Quota esaurita",
  unsupported: "Non disponibile in questa versione",
  clockHint: "Controlla il segreto di accesso e l’orologio del sistema.",
  search: "Ricerca su Zhihu",
  answers: "Estratti delle risposte",
  questions: "Domande per argomento",
  webSearch: "Ricerca web",
  hotList: "Tendenze Zhihu",
  creator: "I miei contenuti e commenti",
  zhida: "Zhihu Zhida",
  connection: "Connessione",
} satisfies Record<keyof typeof zh, string>

export default labels
