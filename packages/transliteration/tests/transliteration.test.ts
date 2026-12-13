import { createHash } from 'node:crypto';

import {
  compose,
  loadLekhani,
  romanWords,
  type AssetName,
} from '@senkanthal/transliteration';
import { beforeAll, expect, test } from 'bun:test';

const assets = new URL('../assets/tamil/', import.meta.url);
const file = (name: AssetName) =>
  Promise.resolve(new Response(Bun.file(new URL(name, assets))));
let model: Awaited<ReturnType<typeof loadLekhani>>;

beforeAll(async () => {
  model = await loadLekhani(file);
});

test('verifies all pinned Lekhani assets and the upstream runner', async () => {
  const checksums = {
    '../assets/tamil/model.q4.gz':
      '0f715e173370265b357c11bbf3890a00431e957077dddbc14d267ef58ab1a35b',
    '../assets/tamil/model.json.gz':
      '5450baa92595c99c7ef9c78327b43e68db77b832a7a21cebc3da150cf1c1299a',
    '../assets/tamil/words.bin.gz':
      '29f766cf2199eda8677b9c976d4740f536f8112e26bf98738ce52302dca04797',
    '../assets/tamil/rerank.json':
      '5831c3eafeefecb7b150f0c1b0ec7ec9e2da92f22c436a1cbd17ff42b55e8e1c',
    '../src/vendor/translit.js':
      'a13917d45b9f6884cdc3e137d173e67511874e301638bf49403fa2aaa308b1c3',
  };
  for (const [path, sha256] of Object.entries(checksums)) {
    expect(
      createHash('sha256')
        .update(await Bun.file(new URL(path, import.meta.url)).bytes())
        .digest('hex')
    ).toBe(sha256);
  }
});

test('preserves separators and supports ranked Tamil and original English per occurrence', () => {
  const input = 'enna, enna seikiraai?\tதமிழ் 😀\n';
  const words = romanWords(input).map((word) => ({
    ...word,
    candidates: model.candidates(word.word),
  }));
  expect(words[0].candidates[0]).toBe('என்ன');
  expect(words[0].candidates.at(-1)).toBe('enna');
  expect(compose(input, words, new Map([[6, 'enna']]))).toBe(
    'என்ன, enna செய்கிறாய்?\tதமிழ் 😀\n'
  );
});

test('handles model load failure and supports scalar inference', async () => {
  await expect(
    loadLekhani(async () => new Response(null, { status: 404 }))
  ).rejects.toThrow('could not be loaded');
  const scalar = await loadLekhani(file, false);
  expect(scalar.simd).toBe(false);
  expect(scalar.candidates('enna')[0]).toBe(model.candidates('enna')[0]);
});
