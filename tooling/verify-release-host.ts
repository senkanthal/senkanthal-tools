import assert from 'node:assert/strict';
import { readdir, readFile } from 'node:fs/promises';
import { join } from 'node:path';

const build = process.argv[2] ?? 'apps/office-addin/dist';
const manifest = await readFile('dist/manifest.xml', 'utf8');
const pane = /<SourceLocation DefaultValue="([^"]+)"\//.exec(manifest)?.[1];
assert(pane, 'Missing default task pane.');
const base = new URL('./', pane);
const urls = new Set(
  [...manifest.matchAll(/DefaultValue="(https:\/\/[^"]+)"/g)].map(
    ([, value]) => value
  )
);

for (const file of await readdir(build, {
  recursive: true,
  withFileTypes: true,
})) {
  if (!file.isFile()) continue;
  const path = join(file.parentPath, file.name).slice(build.length + 1);
  urls.add(new URL(path.replaceAll('\\', '/'), base).href);
}

async function fetchLive(url: URL) {
  for (let attempt = 0; ; attempt++) {
    const response = await fetch(url, {
      redirect: 'error',
      signal: AbortSignal.timeout(30_000),
    });
    if (attempt === 3 || ![404, 429, 502, 503, 504].includes(response.status))
      return response;
    await response.body?.cancel();
    await Bun.sleep(2000 * (attempt + 1));
  }
}

for (const value of urls) {
  const url = new URL(value);
  assert(url.href.startsWith(base.href), `Unexpected release URL ${url.href}`);
  const file = decodeURIComponent(url.pathname.slice(base.pathname.length));
  const expected = await readFile(join(build, file));
  const response = await fetchLive(url);
  assert.equal(response.status, 200, `${url.href} must return HTTP 200.`);
  assert(
    Buffer.from(await response.arrayBuffer()).equals(expected),
    `${url.href} differs from the release build.`
  );

  if (file.endsWith('.html')) {
    assert.match(
      response.headers.get('content-type') ?? '',
      /^text\/html\b/i,
      url.href
    );
    if (file === 'index.html' || file === 'commands.html') {
      assert(
        !response.headers.has('x-frame-options'),
        `${url.href} sends X-Frame-Options.`
      );
      assert(
        !/(?:^|[;,])\s*frame-ancestors\s+(?:'none'|'self')\s*(?:[;,]|$)/i.test(
          response.headers.get('content-security-policy') ?? ''
        ),
        `${url.href} blocks Word with its frame-ancestors policy.`
      );
    }
  }
  if (file.endsWith('.js')) {
    assert.match(
      response.headers.get('content-type') ?? '',
      /(?:java|ecma)script\b/i,
      url.href
    );
  }
  if (file.endsWith('.css')) {
    assert.match(
      response.headers.get('content-type') ?? '',
      /^text\/css\b/i,
      url.href
    );
  }
  if (file.endsWith('.png')) {
    assert.match(
      response.headers.get('content-type') ?? '',
      /^image\/png\b/i,
      url.href
    );
  }
}

console.log(
  `Verified ${urls.size} HTTPS responses against the release build at ${base.href}`
);
