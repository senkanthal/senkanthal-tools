import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

const resolvePackage = createRequire(import.meta.url).resolve;

export default defineConfig(({ command }) => {
  const https =
    command === 'serve' && process.env.SENKANTHAL_HTTP !== '1'
      ? {
          key: readFileSync(
            path.join(
              process.env.USERPROFILE ?? process.env.HOME ?? '',
              '.office-addin-dev-certs/localhost.key'
            )
          ),
          cert: readFileSync(
            path.join(
              process.env.USERPROFILE ?? process.env.HOME ?? '',
              '.office-addin-dev-certs/localhost.crt'
            )
          ),
        }
      : undefined;

  return {
    base: './',
    plugins: [
      react(),
      tailwindcss(),
      {
        name: 'lekhani-notices',
        apply: 'build',
        generateBundle() {
          for (const file of ['LICENSE', 'NOTICE']) {
            this.emitFile({
              type: 'asset',
              fileName: 'licenses/lekhani/' + file,
              source: readFileSync(
                resolvePackage('@senkanthal/transliteration/' + file)
              ),
            });
          }
        },
      },
      {
        name: 'senkanthal-development-csp',
        apply: 'serve',
        transformIndexHtml(html) {
          return html.replace(
            /<meta\s+http-equiv="Content-Security-Policy"[^>]*>/,
            ''
          );
        },
      },
    ],
    resolve: {
      alias: { '@': fileURLToPath(new URL('./src', import.meta.url)) },
    },
    server: { host: 'localhost', port: 3000, strictPort: true, https },
    preview: {
      host: 'localhost',
      port: https ? 3000 : 3001,
      strictPort: true,
      https,
    },
    build: {
      assetsInlineLimit: 0,
      target: 'es2022',
      rolldownOptions: {
        input: {
          office: fileURLToPath(new URL('./index.html', import.meta.url)),
          offline: fileURLToPath(new URL('./offline.html', import.meta.url)),
        },
      },
    },
    worker: { format: 'es' },
  };
});
