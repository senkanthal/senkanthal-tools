import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { homedir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

const resolvePackage = createRequire(import.meta.url).resolve;

export default defineConfig({
  base: './',
  plugins: [
    react(),
    tailwindcss(),
    {
      name: 'senkanthal-pane-startup',
      transformIndexHtml: {
        order: 'post',
        handler(html) {
          if (!html.includes('<!-- pane-startup -->')) return html;
          const startup = readFileSync(
            new URL('./pane-startup.html', import.meta.url),
            'utf8'
          )
            .replace(/\r\n/g, '\n')
            .trim();
          const script = /<script>([\s\S]*?)<\/script>/u.exec(startup)?.[1];
          if (!script) throw new Error('Missing the pane startup script.');
          const hash = createHash('sha256').update(script).digest('base64');
          return html
            .replace(
              "script-src 'self'",
              "script-src 'self' 'sha256-" + hash + "'"
            )
            .replace('<!-- pane-startup -->', () => startup);
        },
      },
    },
    {
      name: 'license-notices',
      apply: 'build',
      generateBundle() {
        this.emitFile({
          type: 'asset',
          fileName: 'licenses/senkanthal/LICENSE',
          source: readFileSync(new URL('../../LICENSE', import.meta.url)),
        });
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
      name: 'senkanthal-development-server',
      apply: 'serve',
      config() {
        if (process.env.SENKANTHAL_HTTP === '1') {
          return { preview: { port: 3001 } };
        }

        const certDirectory = path.join(homedir(), '.office-addin-dev-certs');
        const https = {
          key: readFileSync(path.join(certDirectory, 'localhost.key')),
          cert: readFileSync(path.join(certDirectory, 'localhost.crt')),
        };
        return { server: { https }, preview: { https } };
      },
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
  server: { host: 'localhost', port: 3000, strictPort: true },
  preview: { host: 'localhost', port: 3000, strictPort: true },
  build: {
    assetsInlineLimit: 0,
    license: { fileName: 'licenses/dependencies.md' },
    target: 'es2022',
    rolldownOptions: {
      input: {
        office: fileURLToPath(new URL('./index.html', import.meta.url)),
        offline: fileURLToPath(new URL('./offline.html', import.meta.url)),
      },
    },
  },
  worker: { format: 'es' },
});
