import { resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const buildDir = process.argv[2]
  ? resolve(process.argv[2])
  : fileURLToPath(new URL('../apps/office-addin/dist/', import.meta.url));

if (!(await Bun.file(resolve(buildDir, 'offline.html')).exists())) {
  throw new Error(
    'Offline build missing. Run the build script or pass the path to a prebuilt dist folder.'
  );
}

const server = Bun.serve({
  hostname: '127.0.0.1',
  port: 3002,
  async fetch(request) {
    if (request.method !== 'GET' && request.method !== 'HEAD') {
      return new Response(null, {
        status: 405,
        headers: { Allow: 'GET, HEAD' },
      });
    }
    const pathname = new URL(request.url).pathname;
    const filename = pathname === '/' ? 'offline.html' : pathname.slice(1);
    if (
      filename !== 'offline.html' &&
      !/^(?:assets|icons|licenses\/lekhani)\/[a-z0-9][a-z0-9._-]*$/i.test(
        filename
      )
    )
      return new Response(null, { status: 404 });
    const file = Bun.file(resolve(buildDir, filename));
    if (!(await file.exists())) return new Response(null, { status: 404 });
    return new Response(request.method === 'HEAD' ? null : file, {
      headers: {
        'Content-Type': file.type || 'application/octet-stream',
        'Content-Security-Policy': "connect-src 'self'; frame-ancestors 'none'",
        'Cache-Control': 'no-store',
        'X-Content-Type-Options': 'nosniff',
      },
    });
  },
});

console.log(`Senkanthal Tools Offline: ${server.url.href}`);
