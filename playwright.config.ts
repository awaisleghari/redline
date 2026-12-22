import { defineConfig, devices } from '@playwright/test';

// By default the browser tests run against the production build served by
// `vite preview`, so they exercise the same bundled files a real deployment
// serves. With REDLINE_URL set they run against that address instead: the
// Worker under `wrangler dev`, or the live site.
//   REDLINE_URL=https://useredline.dev npm run test:e2e
// (Docker is still needed: a few tests make deliberately wrong PDFs locally.)
const target = process.env.REDLINE_URL?.replace(/\/+$/, '');

const site = target ?? 'http://localhost:4173';

// Complementary filters use the same tag. New untagged tests always get
// a converter. Local runs without a partition still exercise the full suite.
const partition = process.env.REDLINE_E2E_PARTITION;
if (partition !== undefined && partition !== 'browser' && partition !== 'converter') {
  throw new Error('Unknown REDLINE_E2E_PARTITION');
}
const browserOnly = /(?:^|\s)@browser-only(?:\s|$)/;

export default defineConfig({
  testDir: 'tests/e2e',
  globalSetup: partition === 'browser' ? undefined : './tests/e2e/global-setup.ts',
  grep: partition === 'browser' ? browserOnly : undefined,
  grepInvert: partition === 'converter' ? browserOnly : undefined,
  // A converter on Cloudflare that has gone to sleep takes a while to start again.
  timeout: target ? 240_000 : 120_000,
  fullyParallel: true,
  // Against a deployed site, a few at a time: the converter handles two documents at once per copy.
  workers: target ? 2 : undefined,
  forbidOnly: !!process.env.CI,
  retries: 0,
  reporter: [['list']],
  use: {
    baseURL: site,
    // Bound concurrent V8 compiler tasks per renderer on shared CI cores.
    launchOptions: process.env.REDLINE_CI_BUILT === '1'
      ? { args: ['--js-flags=--wasm-num-compilation-tasks=1'] }
      : undefined,
    // These tests are about the document itself, so they start in the Page view. The room, the list and the panel are in room.spec.ts.
    storageState: { cookies: [], origins: [{ origin: new URL(site).origin, localStorage: [{ name: 'redline.view', value: 'page' }] }] },
    trace: 'off',
    // Where this machine reaches the internet through a proxy, the browser must be told (it does not read HTTPS_PROXY).
    proxy: target && !/\/\/(localhost|127\.0\.0\.1)[:/]?/.test(target) && process.env.HTTPS_PROXY ? { server: process.env.HTTPS_PROXY } : undefined,
  },
  projects: [{ name: 'chromium', use: { ...devices['Desktop Chrome'] } }],
  webServer: target
    ? undefined
    : {
        command: process.env.REDLINE_CI_BUILT === '1' ? 'npm run preview' : 'npm run build && npm run preview',
        url: 'http://localhost:4173',
        reuseExistingServer: !process.env.CI,
        timeout: 180_000,
      },
});
