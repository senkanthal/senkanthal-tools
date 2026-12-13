import { cp, mkdir, readFile, readdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

const root = 'pages-snapshot';
const [mode, tag, channel] = process.argv.slice(2);
if (
  !/^v\d+\.\d+\.\d+(?:-(?:beta|rc)\.\d+)?$/.test(tag ?? '') ||
  !['beta', 'prerelease', 'stable'].includes(channel)
) {
  throw new Error('Expected a supported release tag and channel.');
}
const versionPath = join(root, 'versions', tag);
const exists = (path: string) => Bun.file(path).exists();
if (mode === 'stage' || mode === 'publish') {
  if (await exists(join(versionPath, 'index.html'))) {
    // A tag is immutable once its path has been deployed. Compare the complete snapshot.
    async function compareDirectories(existing: string, candidate: string) {
      const first = (await readdir(existing)).sort();
      const second = (await readdir(candidate)).sort();
      if (JSON.stringify(first) !== JSON.stringify(second))
        throw new Error(`Paths differ under ${existing}.`);
      for (const entry of await readdir(candidate, { withFileTypes: true })) {
        // The first staged tree supplies the original corresponding source archive.
        if (
          existing === join(versionPath, 'source') &&
          entry.name === 'senkanthal-tools.zip'
        )
          continue;
        const left = join(existing, entry.name);
        const right = join(candidate, entry.name);
        if (entry.isDirectory()) await compareDirectories(left, right);
        else if (!(await readFile(left)).equals(await readFile(right)))
          throw new Error(
            `Version is already deployed with different bytes at ${left}.`
          );
      }
    }
    await compareDirectories(versionPath, 'release-site');
  } else {
    await mkdir(join(root, 'versions'), { recursive: true });
    await cp('release-site', versionPath, {
      recursive: true,
      errorOnExist: true,
      force: false,
    });
  }
} else if (mode !== 'rollback') {
  throw new Error('Unknown deployment mode.');
}

if (!(await exists(join(versionPath, 'index.html'))))
  throw new Error('Version is missing from the snapshot.');
if (mode !== 'stage') {
  const channelDirectory = join(root, channel);
  await mkdir(channelDirectory, { recursive: true });
  await writeFile(
    join(channelDirectory, 'index.html'),
    `<!doctype html>
<meta charset="utf-8">
<h1>Senkanthal Tools ${tag}</h1>
<title>Senkanthal Tools</title>
<a href="../versions/${tag}/index.html">Open Senkanthal Tools</a>
<ul>
  <li><a href="https://senkanthal.org/office/download/${channel}/Senkanthal-Tools-Windows.msi">Windows installer</a></li>
  <li><a href="https://senkanthal.org/office/download/${channel}/Senkanthal-Tools-macOS.pkg">macOS installer</a></li>
  <li><a href="https://senkanthal.org/office/download/${channel}/manifest.xml">Word manifest</a></li>
  <li><a href="https://senkanthal.org/office/download/${channel}/SHA256SUMS">Checksums</a></li>
  <li><a href="https://senkanthal.org/office/download/${channel}/INSTALL.md">Installation guide</a></li>
</ul>
<a href="https://github.com/senkanthal/senkanthal-tools/releases/tag/${tag}">Release notes</a>
`
  );
  await writeFile(
    join(channelDirectory, 'release.json'),
    JSON.stringify({ tag }) + '\n'
  );
}
await writeFile(
  join(root, 'index.html'),
  `<!doctype html>
<meta charset="utf-8">
<title>Senkanthal Tools</title>
<h1>Senkanthal Tools for Word</h1>
<ul><li><a href="./stable/">Stable</a></li><li><a href="./prerelease/">Release candidate</a></li><li><a href="./beta/">Beta</a></li></ul>
<a href="https://github.com/senkanthal/senkanthal-tools/releases">Downloads and release notes</a>
`
);
