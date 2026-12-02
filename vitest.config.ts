import { defineConfig } from 'vitest/config'

export default defineConfig({
  test: {
    // Isolate HOME for the whole run (see server/test-setup.ts): no test may
    // reach the developer's real Office WEF manifests.
    setupFiles: ['scripts/test-setup.ts'],
    exclude: ['node_modules/**', 'e2e/**', '.claude/**'],
  },
})
