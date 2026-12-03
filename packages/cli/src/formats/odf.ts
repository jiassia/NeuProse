import { convertOdpToPptx, convertOdtToDocx } from '@neuprose/odf2ooxml'

export async function convertOdt(input: Uint8Array): Promise<{
  bytes: Uint8Array
  detail: Record<string, unknown>
}> {
  const result = await convertOdtToDocx(input)
  return {
    bytes: result.docx,
    detail: { blocks: result.blocks, dropped: result.dropped },
  }
}

export async function convertOdp(input: Uint8Array): Promise<{
  bytes: Uint8Array
  detail: Record<string, unknown>
}> {
  const result = await convertOdpToPptx(input)
  return {
    bytes: result.pptx,
    detail: { slides: result.slides, dropped: result.dropped },
  }
}
