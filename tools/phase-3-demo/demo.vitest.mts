import { defineConfig } from 'vitest/config'

export default defineConfig({
  test: {
    include: ['tools/phase-3-demo/build-demo.mts'],
    environment: 'node',
    testTimeout: 120_000,
  },
})
