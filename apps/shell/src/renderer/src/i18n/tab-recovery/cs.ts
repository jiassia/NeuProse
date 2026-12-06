import type zh from './zh'

const labels = {
  crashed: "Editor na této kartě se neočekávaně zastavil",
  loadFailed: "Tuto kartu se nepodařilo načíst",
  stalled: "Načítání této karty trvá déle než obvykle",
  hint: "Obvykle pomůže znovu načíst.",
  stalledHint: "Můžete počkat nebo načíst znovu.",
  reload: "Načíst znovu",
  close: "Zavřít kartu",
} satisfies Record<keyof typeof zh, string>

export default labels
