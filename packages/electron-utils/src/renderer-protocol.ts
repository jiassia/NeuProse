import { net, protocol } from 'electron'
import { pathToFileURL } from 'node:url'
import {
  DOCX_MEDIA_SCHEME_PRIVILEGE,
  SLIDE_MEDIA_SCHEME_PRIVILEGE,
  RENDERER_SCHEME,
  RENDERER_SCHEME_PRIVILEGE,
  resolveRendererFile,
} from './renderer-scheme'

export function registerRendererScheme(): void {
  protocol.registerSchemesAsPrivileged([
    RENDERER_SCHEME_PRIVILEGE,
    DOCX_MEDIA_SCHEME_PRIVILEGE,
    SLIDE_MEDIA_SCHEME_PRIVILEGE,
  ])
}

const rendererRoots = new Map<string, string>()
let rendererProtocolInstalled = false
export function installRendererProtocol(roots: Record<string, string>): void {
  for (const [name, folder] of Object.entries(roots)) rendererRoots.set(name, folder)
  if (rendererProtocolInstalled) return
  rendererProtocolInstalled = true
  protocol.handle(RENDERER_SCHEME, (request) => {
    const file = resolveRendererFile(rendererRoots, request.url)
    if (!file) return new Response(null, { status: 404 })
    return net
      .fetch(pathToFileURL(file).toString())
      .catch(() => new Response(null, { status: 404 }))
  })
}
