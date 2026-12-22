import { defineConfig, devices } from '@playwright/test';

const PORT = 5174;

export default defineConfig({
  testDir: 'test/visual',
  // One browser, so every picture is taken the same way.
  projects: [{ name: 'chromium', use: { ...devices['Desktop Chrome'] } }],
  use: { baseURL: `http://localhost:${PORT}` },
  // Starts Vite before the tests and stops it after. (`--bypass-lock`: Vite
  // otherwise refuses to start while `npm run demo` is open.)
  webServer: {
    command: `npx vite --port ${PORT} --strictPort --bypass-lock`,
    url: `http://localhost:${PORT}/test/visual/index.html`,
    reuseExistingServer: !process.env.CI,
  },
  expect: {
    toHaveScreenshot: {
      // How different two colours must be before a pixel counts as changed
      // (0 to 1). Playwright's default, 0.2, lets light colours pass as
      // white: a pale peach fill turned white would not be caught.
      threshold: 0.05,
      // Allow a tiny difference (0.1% of pixels) for anti-aliasing noise.
      maxDiffPixelRatio: 0.001,
    },
  },
});
