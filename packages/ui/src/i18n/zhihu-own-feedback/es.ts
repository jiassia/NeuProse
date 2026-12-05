import type zh from './zh'

const labels = {
  heading: "Comentarios sobre tus publicaciones",
  description: "Los comentarios pertenecen a la publicación que selecciones de la cuenta titular de la clave. Puedes usarlos como referencia en este borrador.",
  list: "Leer mis publicaciones",
  comments: "Leer comentarios",
  clear: "Revocar acceso",
  partial: "La plataforma no proporcionó una página siguiente válida.",
  emptyWorks: "No se encontraron publicaciones aptas.",
  emptyComments: "Esta página no devolvió comentarios.",
} satisfies Record<keyof typeof zh, string>

export default labels
