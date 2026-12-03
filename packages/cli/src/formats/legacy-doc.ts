import { convertLegacyDocToDocx, LegacyDocError } from '@neuprose/doc2docx'
import { CliError, EXIT } from '../result'

export async function convertLegacyDoc(input: Uint8Array): Promise<{
  bytes: Uint8Array
  detail: Record<string, unknown>
}> {
  try {
    const result = await convertLegacyDocToDocx(input)
    return { bytes: result.docx, detail: { warnings: result.warnings } }
  } catch (error) {

    if (error instanceof LegacyDocError)
      throw new CliError(EXIT.conversion, error.message, { reason: error.code })
    throw error
  }
}
