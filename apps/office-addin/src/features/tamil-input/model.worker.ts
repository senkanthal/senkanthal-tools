import { loadLekhani, type AssetName } from '@senkanthal/transliteration';

import model from '@senkanthal/transliteration/assets/tamil/model.q4.gz?url';
import json from '@senkanthal/transliteration/assets/tamil/model.json.gz?url';
import words from '@senkanthal/transliteration/assets/tamil/words.bin.gz?url';
import rerank from '@senkanthal/transliteration/assets/tamil/rerank.json?url';

const assets: Record<AssetName, string> = {
  'model.q4.gz': model,
  'model.json.gz': json,
  'words.bin.gz': words,
  'rerank.json': rerank,
};

let decoder: ReturnType<typeof loadLekhani> | undefined;
let latest = 0;

self.addEventListener(
  'message',
  async ({ data }: MessageEvent<{ id: number; words: string[] }>) => {
    latest = data.id;
    try {
      decoder ??= loadLekhani((name) =>
        fetch(assets[name], { credentials: 'same-origin' })
      );
      const engine = await decoder;
      const results: string[][] = [];
      for (const [index, word] of data.words.entries()) {
        // Give a newer request a chance to replace a long paste.
        if (index % 8 === 0)
          await new Promise((resolve) => setTimeout(resolve, 0));
        if (latest !== data.id) return;
        results.push(engine.candidates(word));
      }
      self.postMessage({ id: data.id, results });
    } catch {
      decoder = undefined;
      if (latest === data.id) self.postMessage({ id: data.id, error: true });
    }
  }
);
