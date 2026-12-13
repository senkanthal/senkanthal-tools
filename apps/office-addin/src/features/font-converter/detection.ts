import { regExpList } from 'tamil-language-tools-and-assets';

import { convert, encodings } from '@/features/font-converter/encoding';

const tamil = /[\u0b80-\u0bff]/u;
const tamilText = /^[\u0b80-\u0bff\p{P}\p{N}]+$/u;
const latin = /^\p{Script=Latin}[\p{Script=Latin}\p{M}'’-]*[.!?,]?$/u;
const fontDefaults = new Map([
  ['Bamini', 'Bamini'],
  ['Keyman', 'TamilBible'],
  ['Tab', 'TABMylai'],
  ['Tscii', 'TSCu_Paranar'],
  ['Stmzh', 'STMZH - 066'],
  ['StmzhAnsi', 'STMZH - 066'],
]);

export const autoDetect = 'auto';

export function targetFont(encoding: string, mac: boolean) {
  return encoding === 'Unicode'
    ? mac
      ? 'Tamil Sangam MN'
      : 'Nirmala UI'
    : (fontDefaults.get(encoding) ?? '');
}

export type Evidence = 'detected' | 'inferred' | 'unknown';
export type TextRange = {
  start: number;
  end: number;
  label: string;
  evidence: Evidence;
  encoding?: string;
};

export type TextRun = { text: string; font: string; tamilFont: string };

function legacyFont(font: string, text: string) {
  const name = font.trim().toLowerCase();
  if (/^stmzh\s*-?\s*\d+$/u.test(name)) {
    return /\p{Co}/u.test(text) ? 'Stmzh' : 'StmzhAnsi';
  }
  return encodings.find(
    (encoding) =>
      encoding !== 'Unicode' &&
      (name === encoding.toLowerCase() ||
        name === fontDefaults.get(encoding)?.toLowerCase())
  );
}

function roundTrips(text: string, source: string) {
  const decoded = convert(text, source, 'Unicode');
  return decoded.text !== text &&
    tamil.test(decoded.text) &&
    tamilText.test(decoded.text) &&
    decoded.warnings.length === 0
    ? decoded.text
    : undefined;
}

const ambiguousGlyphs = new Map<string, string[]>();
for (const [key, table] of Object.entries(regExpList)) {
  if (!key.startsWith('Uni')) continue;
  const spellings = new Map<string, Set<string>>();
  for (const [pattern, glyphs] of table) {
    const patterns = spellings.get(glyphs) ?? new Set<string>();
    patterns.add(String(pattern));
    spellings.set(glyphs, patterns);
  }
  ambiguousGlyphs.set(
    key.slice(3),
    [...spellings]
      .filter(([glyphs, patterns]) => glyphs && patterns.size > 1)
      .map(([glyphs]) => glyphs)
  );
}

// A canonical round trip can still have a second reading. Compare
// independently round-trippable splits against the full-word reading.
function ambiguous(text: string, source: string, decoded: string) {
  if (
    text.length > 128 ||
    ambiguousGlyphs.get(source)?.some((glyphs) => text.includes(glyphs))
  )
    return true;
  for (let i = 1; i < text.length; i++) {
    const left = roundTrips(text.slice(0, i), source);
    if (!left) continue;
    const right = roundTrips(text.slice(i), source);
    if (
      right &&
      /^[\u0b80-\u0bff]+$/u.test(left + right) &&
      left + right !== decoded
    )
      return true;
  }
  return false;
}

export function analyzeRuns(
  runs: readonly TextRun[],
  cache = new Map<string, boolean>()
) {
  const ranges: TextRange[] = [];
  const text = runs.map((run) => run.text).join('');
  let offset = 0;
  const spans: { font: string; start: number; end: number }[] = [];
  for (const run of runs) {
    for (const part of run.text.matchAll(
      /[\u0b80-\u0bff]+|[^\u0b80-\u0bff]+/gu
    )) {
      const font = tamil.test(part[0]) ? '' : run.font;
      const start = offset + part.index;
      const end = start + part[0].length;
      const last = spans.at(-1);
      if (last?.font === font) last.end = end;
      else spans.push({ font, start, end });
    }
    offset += run.text.length;
  }

  for (const { font, start, end } of spans) {
    for (const match of text
      .slice(start, end)
      .matchAll(/[\u0b80-\u0bff]+|[^\s\u0b80-\u0bff]+|\s+/gu)) {
      const token = match[0];
      const position = start + match.index;
      const bounds = { start: position, end: position + token.length };
      if (tamil.test(token)) {
        ranges.push({
          ...bounds,
          label: 'Unicode Tamil',
          evidence: 'detected',
          encoding: 'Unicode',
        });
      } else if (/^\s+$/u.test(token)) {
        ranges.push({ ...bounds, label: 'Whitespace', evidence: 'detected' });
      } else {
        const encoding = legacyFont(font, token);
        const key = encoding + '\0' + token;
        let confident = cache.get(key);
        if (encoding && confident === undefined) {
          const decoded = roundTrips(token, encoding);
          confident = Boolean(decoded && !ambiguous(token, encoding, decoded));
          if (cache.size < 4096) cache.set(key, confident);
        }
        if (encoding && confident) {
          ranges.push({
            ...bounds,
            label: encoding,
            evidence: 'inferred',
            encoding,
          });
        } else if (!encoding && latin.test(token)) {
          ranges.push({ ...bounds, label: 'Latin text', evidence: 'inferred' });
        } else if (!encoding && /^[\p{P}\p{N}]+$/u.test(token)) {
          ranges.push({
            ...bounds,
            label: 'Numbers and punctuation',
            evidence: 'detected',
          });
        } else {
          ranges.push({
            ...bounds,
            label: 'Unknown or ambiguous',
            evidence: 'unknown',
          });
        }
      }
    }
  }
  return { text, ranges };
}

export function replacement(
  range: TextRange,
  text: string,
  source: string,
  target: string,
  override: boolean
) {
  const encoding =
    override &&
    range.encoding !== 'Unicode' &&
    range.label !== 'Whitespace' &&
    range.label !== 'Numbers and punctuation'
      ? source
      : range.encoding;
  if (
    !encoding ||
    encoding === target ||
    (source !== autoDetect && source !== encoding)
  )
    return;

  const result = convert(text, encoding, target);
  return result.warnings.length === 0 &&
    result.text !== text &&
    (encoding === 'Unicode' || roundTrips(text, encoding))
    ? { text: result.text, encoding }
    : undefined;
}
