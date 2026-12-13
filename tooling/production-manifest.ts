import { mkdir, readFile, writeFile } from 'node:fs/promises';

const input = process.argv[2];
if (
  !input ||
  !/^https:\/\/[a-z\d.-]+(?::\d+)?(?:\/[a-z\d._~%/-]*)?$/i.test(input)
) {
  throw new Error(
    'Pass the HTTPS deployment URL, optionally including a path.'
  );
}
const url = new URL(input);
if (['localhost', '127.0.0.1'].includes(url.hostname)) {
  throw new Error('Use a publicly reachable HTTPS deployment URL.');
}
const source = await readFile('apps/office-addin/manifest.xml', 'utf8');
await mkdir('dist', { recursive: true });
await writeFile(
  'dist/manifest.xml',
  source.replaceAll('https://localhost:3000', input.replace(/\/$/, ''))
);
console.log('Wrote dist/manifest.xml');
