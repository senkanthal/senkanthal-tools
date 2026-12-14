import { expect, it } from 'bun:test';
import { readFile } from 'node:fs/promises';

const root = new URL('../scripts/office/', import.meta.url);
const files = [
  'install.ps1',
  'update.ps1',
  'uninstall.ps1',
  'install.sh',
  'update.sh',
  'uninstall.sh',
];

it('ships native installers with the production identity and distribution origin', async () => {
  const source = await Promise.all(
    files.map((file) => readFile(new URL(file, root), 'utf8'))
  );
  expect(source[0]).toContain('3cbbf743-a810-4706-8cdb-52356548a384');
  expect(source[3]).toContain('3cbbf743-a810-4706-8cdb-52356548a384');
  for (const text of [source[0], source[1], source[3], source[4]]) {
    expect(text).toContain('https://dist.senkanthal.org/office');
  }
  for (const text of source) {
    expect(text).not.toContain('e775e609-9055-4393-a555-c5dc893477ae');
  }
  expect(source[0]).toContain(
    'HKCU:\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer'
  );
  expect(source[4]).toContain('curl -fsSL --proto');
});

it('keeps the release workflow product-agnostic at the distribution boundary', async () => {
  const workflow = await readFile(
    new URL('../.github/workflows/office-r2.yml', import.meta.url),
    'utf8'
  );
  expect(workflow).toContain('product: office');
  expect(workflow).toContain('scripts/office/install.ps1');
  expect(workflow).toContain('channel=stable');
});
