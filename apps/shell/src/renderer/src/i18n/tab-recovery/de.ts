import type zh from './zh'

const labels = {
  crashed: "Der Editor in diesem Tab wurde unerwartet beendet",
  loadFailed: "Dieser Tab konnte nicht geladen werden",
  stalled: "Dieser Tab lädt länger als üblich",
  hint: "Neu laden behebt das meist.",
  stalledHint: "Sie können warten oder neu laden.",
  reload: "Neu laden",
  close: "Tab schließen",
} satisfies Record<keyof typeof zh, string>

export default labels
