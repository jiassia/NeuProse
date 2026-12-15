import { defineConfig } from 'vitest/config'

export default defineConfig({
  test: {
    include: ['tests/**/*.test.ts'],
    // Each MCP worker loads the document engines; bound concurrent cold imports on CI.
    maxWorkers: 4,
    hookTimeout: 60000,
    testTimeout: 60000,
  },
})
