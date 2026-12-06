import type zh from './zh'

const labels = {
  crashed: "De editor in dit tabblad is onverwacht gestopt",
  loadFailed: "Dit tabblad kon niet worden geladen",
  stalled: "Dit tabblad laadt langer dan normaal",
  hint: "Opnieuw laden verhelpt dit meestal.",
  stalledHint: "U kunt wachten of opnieuw laden.",
  reload: "Opnieuw laden",
  close: "Tabblad sluiten",
} satisfies Record<keyof typeof zh, string>

export default labels
