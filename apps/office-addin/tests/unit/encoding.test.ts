import { expect, test } from 'bun:test';
import { availableRegExp } from 'tamil-language-tools-and-assets';

import {
  convert,
  encodings,
  identifyEncoding,
} from '@/features/font-converter/encoding';

test('discovers all paired mappings and round-trips Bamini', () => {
  expect(encodings).toEqual([
    'Unicode',
    ...availableRegExp
      .map(String)
      .filter(
        (name) =>
          !name.startsWith('Uni') &&
          availableRegExp.some((key) => key === 'Uni' + name)
      )
      .sort(),
  ]);
  expect(convert('தமிழ்', 'Unicode', 'Bamini').text).toBe('jkpo;');
  expect(convert('jkpo;', 'Bamini', 'Unicode')).toEqual({
    text: 'தமிழ்',
    warnings: [],
  });
  expect(
    convert(convert('தமிழ்', 'Unicode', 'Bamini').text, 'Bamini', 'Tab').text
  ).toBe(convert('தமிழ்', 'Unicode', 'Tab').text);
});

test('recognizes visible Unicode and flags lossy conversions', () => {
  expect(identifyEncoding('தமிழ்')).toBe('Unicode');
  expect(identifyEncoding('jkpo;')).toBeNull();
  expect(convert('ௐ', 'Unicode', 'Bamini').text).toBe('ௐ');
  expect(
    convert('English தமிழ்', 'Unicode', 'Bamini').warnings.length
  ).toBeGreaterThan(0);
  expect(convert('கொ', 'Unicode', 'Bamini').text).toBe(
    convert('கொ', 'Unicode', 'Bamini').text
  );
});
