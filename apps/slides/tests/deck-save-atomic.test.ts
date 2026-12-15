import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

describe('deck saves in the Slides main module', () => {
  const source = readFileSync(join(import.meta.dirname, '../src/main/slides-main.ts'), 'utf8')

  it('stream the package into the temp that atomicWriteVia publishes', () => {
    expect(source).toContain(
      "import { atomicWriteFile, atomicWriteVia } from '@neuprose/electron-utils/atomic-write'",
    )
    expect(source).toMatch(/atomicWriteVia\(filePath, async \(tmp\) => \{\s*await savePptxToFile\(opened, tmp\)/)
  })

  it("never hand savePptxToFile the deck's own path", () => {

    expect(source.match(/savePptxToFile\([^)]*\)/g)).toEqual(['savePptxToFile(opened, tmp)'])

  })
})
