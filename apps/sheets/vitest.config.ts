import { defineConfig } from 'vitest/config'

export default defineConfig({
  test: {
    maxWorkers: 4,
    environment: 'node',
    include: ['tests/**/*.test.ts'],
  },
})
