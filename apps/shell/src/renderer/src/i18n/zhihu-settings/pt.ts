import type zh from './zh'

const labels = {
  section: "Conhecimento externo",
  enable: "Ativar Zhihu",
  keyLink: "Obter segredo de acesso",
  docsLink: "Documentação oficial",
  testHint: "Consultar a cota é grátis. Pesquisas e outras solicitações podem gerar cobranças.",
  draftTest: "Testar o segredo digitado",
  savedTest: "Testar a credencial salva",
  sessionStorage: "Somente nesta sessão. Insira o segredo novamente após reiniciar.",
  systemStorage: "Criptografado pelo sistema",
  refreshQuota: "Atualizar cota",
  quota: "Cota grátis de hoje",
  unknown: "Desconhecido",
  off: "Desativado",
  pending: "Não verificado",
  connected: "Conectado",
  unavailable: "Indisponível",
  restricted: "Permissão negada",
  exhausted: "Cota esgotada",
  unsupported: "Indisponível nesta versão",
  clockHint: "Verifique o segredo de acesso e o horário do sistema.",
  search: "Pesquisa no Zhihu",
  answers: "Trechos de respostas",
  questions: "Perguntas por tema",
  webSearch: "Pesquisa na web",
  hotList: "Em alta no Zhihu",
  creator: "Meus conteúdos e comentários",
  zhida: "Zhihu Zhida",
  connection: "Conexão",
} satisfies Record<keyof typeof zh, string>

export default labels
