import { loadLekhani, type AssetName } from '@senkanthal/transliteration';
import { applyMapping, regExpList } from 'tamil-language-tools-and-assets';

const assetPath = (name: AssetName) =>
  import.meta.resolve('@senkanthal/transliteration/assets/tamil/' + name);
const file = (name: AssetName) =>
  Promise.resolve(new Response(Bun.file(new URL(assetPath(name)))));
const before = process.memoryUsage();
const start = performance.now();
const model = await loadLekhani(file);
const loaded = performance.now();
model.candidates('vanakkam');
const cold = performance.now();
const words = ['enna', 'tamil', 'nanri', 'nalam', 'vaazhga', 'seikiraai'];
const uncached = words.map((word) => {
  const time = performance.now();
  model.candidates(word);
  return performance.now() - time;
});
const warm = performance.now();
for (let i = 0; i < 10_000; i++) model.candidates(words[i % words.length]);
const cached = performance.now();
const text = 'jkpo; '.repeat(15_000);
const encoding = performance.now();
applyMapping(text, regExpList.Bamini);
console.log(
  JSON.stringify(
    {
      runtime: `Bun ${Bun.version} ${process.platform}/${process.arch}`,
      simd: model.simd,
      loadMs: loaded - start,
      coldMs: cold - loaded,
      uncachedWordMs: uncached,
      cachedMeanMs: (cached - warm) / 10_000,
      conversionCodeUnits: text.length,
      conversionMs: performance.now() - encoding,
      processRssDeltaBytes: process.memoryUsage().rss - before.rss,
    },
    null,
    2
  )
);
