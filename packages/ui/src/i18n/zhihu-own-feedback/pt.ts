import type zh from './zh'

const labels = {
  heading: "Comentários sobre suas publicações",
  description: "Os comentários vêm da publicação selecionada da conta que possui o segredo de acesso. Adicione-os como referência para este rascunho.",
  list: "Ler minhas publicações",
  comments: "Ler comentários",
  clear: "Revogar acesso",
  partial: "A plataforma não forneceu a próxima página.",
  emptyWorks: "Nenhuma publicação elegível.",
  emptyComments: "Esta página não trouxe comentários.",
} satisfies Record<keyof typeof zh, string>

export default labels
