import { defineConfig } from 'vitest/config'
import { playwright } from '@vitest/browser-playwright'
import react from '@vitejs/plugin-react'

export default defineConfig({
  plugins: [react()],
  optimizeDeps: {
    include: ['react-dom/client'],
  },
  test: {
    browser: {
      enabled: true,
      provider: playwright(),
      // Always headless: Vitest defaults to a visible browser outside CI, which pops windows
      // (and crash dialogs) on the developer's desktop while agents run tests.
      headless: true,
      instances: [{ browser: 'chromium' }],
    },
    testTimeout: 180_000, // GLA/NHG tests run ~2 million cycles in-browser; tests should not override this with a shorter limit
    onConsoleLog: () => (process.env.VERBOSE_TESTS ? undefined : false), // suppress WASM console.log noise
  },
})
