import { convertPptToPptx, LegacyPptError } from '@neuprose/ppt2pptx'
import { CliError, EXIT } from '../result'

export async function convertLegacyPpt(input: Uint8Array): Promise<{
  bytes: Uint8Array
  detail: Record<string, unknown>
}> {
  try {
    const result = await convertPptToPptx(input)
    return {
      bytes: result.bytes,
      detail: { slides: result.slideCount, warnings: result.warnings },
    }
  } catch (error) {

    if (error instanceof LegacyPptError)
      throw new CliError(EXIT.conversion, error.message, { reason: error.code })
    throw error
  }
}
