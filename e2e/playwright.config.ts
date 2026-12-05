import { defineConfig } from '@playwright/test'

export default defineConfig({
  testDir: '.',
  outputDir: './test-results',
  timeout: 90_000,
  fullyParallel: false,
  workers: 1,
  retries: 0,

  snapshotPathTemplate: '{testDir}/visual-baselines/{arg}{ext}',
  expect: { timeout: 15_000 },
  reporter: [['list'], ['html', { outputFolder: './playwright-report', open: 'never' }]],
})
