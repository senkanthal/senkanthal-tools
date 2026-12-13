import { readFile } from 'node:fs/promises';

const version = JSON.parse(await readFile('package.json', 'utf8')).version;
const parts =
  /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-(beta|rc)\.([1-9]\d?))?$/.exec(
    version
  );
if (!parts) throw new Error('Use X.Y.Z, X.Y.Z-beta.N, or X.Y.Z-rc.N.');
const [, major, minor, patch, stage, sequence] = parts;
if (
  +major > 254 ||
  +minor > 255 ||
  +patch > 654 ||
  (sequence && +sequence > 49)
) {
  throw new Error('Release version exceeds the supported MSI version range.');
}
for (const file of [
  'apps/office-addin/package.json',
  'packages/transliteration/package.json',
]) {
  if (JSON.parse(await readFile(file, 'utf8')).version !== version)
    throw new Error(`Version mismatch in ${file}.`);
}

const ordinal =
  stage === 'beta' ? +sequence : stage === 'rc' ? 49 + +sequence : 99;
export const release = {
  tag: `v${version}`,
  channel: stage === 'beta' ? 'beta' : stage === 'rc' ? 'prerelease' : 'stable',
  office: [1 + +major, minor, patch, ordinal].join('.'),
  msi: [1 + +major, minor, +patch * 100 + ordinal].join('.'),
};
if (process.env.RELEASE_TAG && process.env.RELEASE_TAG !== release.tag) {
  throw new Error('The release tag must match the package version.');
}
