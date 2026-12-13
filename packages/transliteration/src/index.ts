import { Transliterator } from '#vendor/translit';

export type AssetName =
  'model.q4.gz' | 'model.json.gz' | 'words.bin.gz' | 'rerank.json';
type ReadAsset = (name: AssetName) => Promise<Response>;

export async function loadLekhani(readAsset: ReadAsset, simd = true) {
  async function read(name: AssetName) {
    const response = await readAsset(name);
    if (!response.ok) throw new Error('Lekhani assets could not be loaded.');
    return response;
  }

  const [model, json, words, rerank] = await Promise.all([
    read('model.q4.gz').then((response) => response.arrayBuffer()),
    read('model.json.gz').then((response) => response.arrayBuffer()),
    read('words.bin.gz').then((response) => response.arrayBuffer()),
    read('rerank.json').then((response) => response.json()),
  ]);
  const options = { model, json, words, rerank };
  let runner: Transliterator;
  try {
    runner = await Transliterator.load({ ...options, simd });
  } catch (error) {
    if (!simd || !(error instanceof WebAssembly.CompileError)) throw error;
    runner = await Transliterator.load({ ...options, simd: false });
  }

  return {
    simd: runner.simd,
    candidates(word: string) {
      if (word.length > 61) return [word];
      const tamil = runner.word(word).candidates.map(({ text }) => text);
      return [...new Set([...tamil, word])];
    },
  };
}

export function romanWords(input: string) {
  const words = [];
  for (const match of input.matchAll(/[A-Za-z]+/g)) {
    words.push({ word: match[0], offset: match.index });
  }
  return words;
}

export function compose(
  input: string,
  words: readonly {
    word: string;
    offset: number;
    candidates: readonly string[];
  }[],
  choices: ReadonlyMap<number, string> = new Map()
) {
  let output = '';
  let end = 0;
  for (const { word, offset, candidates } of words) {
    output +=
      input.slice(end, offset) + (choices.get(offset) ?? candidates[0] ?? word);
    end = offset + word.length;
  }
  return output + input.slice(end);
}
