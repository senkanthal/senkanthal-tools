import { defineConfig } from '@playwright/test';

export default defineConfig({
  testDir: 'apps/office-addin/tests/browser',
  use: { baseURL: 'http://localhost:3001' },
  webServer: [
    {
      command: 'vite preview apps/office-addin',
      url: 'http://localhost:3001',
      env: { SENKANTHAL_HTTP: '1' },
      reuseExistingServer: false,
    },
    {
      command: 'bun tooling/serve-offline.ts',
      url: 'http://127.0.0.1:3002',
      reuseExistingServer: false,
    },
  ],
});
