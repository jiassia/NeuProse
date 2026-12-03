// @ts-nocheck — generation layer ported verbatim from untyped JS; it is typed










import { Packer } from 'docx'
import {
  addPageBackgroundFloat,
  createDocument,
  partitionIr,
  renderSection,
} from './generate/page-settings'
import { createRenderContext } from './generate/render-context'
import { Generator } from './generate/renderer'

async function generateDocx(ir, images, options = {}) {
  const parts = partitionIr(ir)
  const context = createRenderContext(parts.docSettings, options)
  const generator = new Generator(images, context)
  addPageBackgroundFloat(generator, parts.pageBgNode)
  const rendered = renderSection(generator, parts)
  const document = createDocument(context, parts, rendered, generator)
  return Packer.toBuffer(document)
}

export { generateDocx }
