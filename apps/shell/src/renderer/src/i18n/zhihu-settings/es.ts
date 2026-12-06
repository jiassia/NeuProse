import type zh from './zh'

const labels = {
  section: "Conocimiento externo",
  enable: "Activar Zhihu",
  keyLink: "Obtener una clave de acceso",
  docsLink: "Documentación oficial",
  testHint: "Consultar la cuota es gratis. Las búsquedas y otras solicitudes pueden generar cargos.",
  draftTest: "Probar clave ingresada",
  savedTest: "Probar credencial guardada",
  sessionStorage: "Solo esta sesión. Vuelve a introducir la clave tras reiniciar.",
  systemStorage: "Cifrada por el sistema",
  refreshQuota: "Actualizar cuota",
  quota: "Cuota gratuita de hoy",
  unknown: "Desconocido",
  off: "Desactivado",
  pending: "Sin verificar",
  connected: "Conectado",
  unavailable: "No disponible",
  restricted: "Permiso denegado",
  exhausted: "Cuota agotada",
  unsupported: "No disponible en esta versión",
  clockHint: "Comprueba la clave de acceso y el reloj del sistema.",
  search: "Búsqueda en Zhihu",
  answers: "Extractos de respuestas",
  questions: "Preguntas por tema",
  webSearch: "Búsqueda web",
  hotList: "Tendencias de Zhihu",
  creator: "Mis contenidos y comentarios",
  zhida: "Zhihu Zhida",
  connection: "Conexión",
} satisfies Record<keyof typeof zh, string>

export default labels
