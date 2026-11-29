import { existsSync } from 'node:fs';
import { defineConfig } from '@playwright/test';
const labs = new URL('http://127.0.0.1:4173');
export default defineConfig({
  testDir: 'e2e',
  workers: 1,
  timeout: 30_000,
  use: {
    baseURL: labs.origin,
    headless: true,
    launchOptions: {
      executablePath:
        process.env.CHROMIUM_PATH ??
        (existsSync('/usr/bin/chromium') ? '/usr/bin/chromium' : undefined),
      args: ['--no-sandbox'],
    },
  },
  webServer: {
    command: `npm run labs -- --strict-port --host ${labs.hostname} --port ${labs.port}`,
    url: labs.origin,
    reuseExistingServer: !process.env.CI,
    timeout: 60_000,
  },
});
