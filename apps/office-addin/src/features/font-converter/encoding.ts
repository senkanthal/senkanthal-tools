import { applyMapping, regExpList } from 'tamil-language-tools-and-assets';

const mapping = new Map(Object.entries(regExpList));
export const encodings = [
  'Unicode',
  ...[...mapping.keys()]
    .filter((name) => !name.startsWith('Uni') && mapping.has('Uni' + name))
    .sort(),
];
const tamil = /[\u0b80-\u0bff]/u;
const privateUse = /\p{Co}/u;

export type Conversion = { text: string; warnings: string[] };

export function identifyEncoding(text: string) {
  // Ordinary Latin characters overlap with many legacy Tamil encodings.
  return tamil.test(text) &&
    !privateUse.test(text) &&
    !/\p{Script=Latin}/u.test(text)
    ? 'Unicode'
    : null;
}

export function convert(
  text: string,
  source: string,
  target: string
): Conversion {
  if (!encodings.includes(source) || !encodings.includes(target)) {
    throw new Error('Choose a supported source and target encoding.');
  }
  if (source === target) return { text, warnings: [] };
  const decode = (input: string, encoding: string) =>
    encoding === 'Unicode'
      ? input
      : applyMapping(input, mapping.get(encoding)!);
  const encode = (input: string, encoding: string) =>
    encoding === 'Unicode'
      ? input
      : applyMapping(input, mapping.get('Uni' + encoding)!);
  const unicode = decode(text, source);
  const output = encode(unicode, target);
  const warnings: string[] = [];
  if (source !== 'Unicode' && encode(unicode, source) !== text) {
    warnings.push(
      'The source does not round-trip exactly. It may contain ambiguous legacy mappings.'
    );
  }
  if (
    target !== 'Unicode' &&
    decode(output, target) !== unicode.normalize('NFC')
  ) {
    warnings.push(
      'The target cannot round-trip all characters. Check unsupported characters and any English text.'
    );
  }
  if (privateUse.test(unicode))
    warnings.push('Some private-use characters remain in the Unicode result.');
  return { text: output, warnings };
}
