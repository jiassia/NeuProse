import { convertHwpToDocx, HwpConvertError } from '@neuprose/hwp2docx'
import { CliError, EXIT } from '../result'

export async function convertHwp(input: Uint8Array): Promise<{
  bytes: Uint8Array
  detail: Record<string, unknown>
}> {
  try {
    const result = await convertHwpToDocx(input)
    return {
      bytes: result.docx,
      detail: {
        blocks: result.blocks,
        dropped: result.dropped,
        ...(result.via ? { via: result.via } : {}),
      },
    }
  } catch (err) {
    if (err instanceof HwpConvertError) {
      const message = err.message
      throw new CliError(EXIT.conversion, message, { reason: err.code })
    }
    throw err
  }
}
