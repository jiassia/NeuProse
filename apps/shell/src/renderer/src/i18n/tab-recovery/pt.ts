import type zh from './zh'

const labels = {
  crashed: "O editor desta aba parou inesperadamente",
  loadFailed: "Esta aba não carregou",
  stalled: "Esta aba está demorando mais que o normal para carregar",
  hint: "Recarregar costuma resolver.",
  stalledHint: "Você pode aguardar ou recarregar.",
  reload: "Recarregar",
  close: "Fechar aba",
} satisfies Record<keyof typeof zh, string>

export default labels
