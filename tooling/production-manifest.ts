import { mkdir, readFile, writeFile } from 'node:fs/promises';

import { release } from './release-version';

const input = process.argv[2] ?? process.env.OFFICE_BASE_URL;
if (!input || !/^https:\/\/[a-z\d.-]+(?:\/[a-z\d._~/-]*)?$/i.test(input)) {
  throw new Error('Set OFFICE_BASE_URL to the deployed HTTPS base URL.');
}
const url = new URL(input.replace(/\/$/, '') + '/');
if (
  !url.hostname.includes('.') ||
  /^(?:\d+\.){3}\d+$/.test(url.hostname) ||
  /(?:^|\.)(?:example\.(?:com|net|org)|localhost|local|test|invalid)$/.test(
    url.hostname
  ) ||
  url.href !== input.replace(/\/$/, '') + '/'
) {
  throw new Error('Use the canonical public HTTPS base URL.');
}

const base = url.href.slice(0, -1);
const source = await readFile('apps/office-addin/manifest.xml', 'utf8');
const manifest = source
  .replace(/<Id>[^<]+<\/Id>/, '<Id>3cbbf743-a810-4706-8cdb-52356548a384</Id>')
  .replace(/<Version>[^<]+<\/Version>/, `<Version>${release.office}</Version>`)
  .replace(
    /<SupportUrl [^>]+\/>/,
    `<SupportUrl DefaultValue="${base}/support.html"/>`
  )
  .replaceAll('https://localhost:3000', base);
await mkdir('dist', { recursive: true });
await writeFile('dist/manifest.xml', manifest);
console.log(`Wrote dist/manifest.xml for ${release.tag}`);
