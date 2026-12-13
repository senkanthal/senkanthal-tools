import { mkdir, readFile, writeFile } from 'node:fs/promises';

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

const version = JSON.parse(await readFile('package.json', 'utf8')).version;
const beta =
  /^(0|[1-9]\d{0,4})\.(0|[1-9]\d{0,4})\.(0|[1-9]\d{0,4})-beta\.([1-9]\d{0,4})$/.exec(
    version
  );
if (!beta)
  throw new Error('Expected a package version in the form X.Y.Z-beta.N.');
for (const file of [
  'apps/office-addin/package.json',
  'packages/transliteration/package.json',
]) {
  if (JSON.parse(await readFile(file, 'utf8')).version !== version) {
    throw new Error(`Version mismatch in ${file}.`);
  }
}
if (process.env.RELEASE_TAG && process.env.RELEASE_TAG !== `v${version}`) {
  throw new Error('The release tag must match the package version.');
}

const manifestMajor = Number(beta[1]) + 1;
if (manifestMajor > 99999)
  throw new Error('Office manifest major version exceeds five digits.');
const officeVersion = [manifestMajor, ...beta.slice(2)].join('.');
const base = url.href.slice(0, -1);
const source = await readFile('apps/office-addin/manifest.xml', 'utf8');
const manifest = source
  .replace(/<Id>[^<]+<\/Id>/, '<Id>3cbbf743-a810-4706-8cdb-52356548a384</Id>')
  .replace(/<Version>[^<]+<\/Version>/, `<Version>${officeVersion}</Version>`)
  .replace(
    /<SupportUrl [^>]+\/>/,
    `<SupportUrl DefaultValue="${base}/support.html"/>`
  )
  .replaceAll('https://localhost:3000', base);
await mkdir('dist', { recursive: true });
await writeFile('dist/manifest.xml', manifest);
console.log(`Wrote dist/manifest.xml for v${version}`);
