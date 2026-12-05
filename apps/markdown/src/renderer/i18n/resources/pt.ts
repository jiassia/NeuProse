import type zh from './zh'

export default {
  check: "Verificar recursos",
  missing: "Ficheiro em falta",
  unchecked: "Não verificado",
  missingAnchor: "Âncora do título não encontrada",
  diagramError: "Falha ao apresentar o diagrama",
  checked: "Verificados",
  partial: "Verificação parcial",
  busy: "A verificar…",
} satisfies Record<keyof typeof zh, string>
