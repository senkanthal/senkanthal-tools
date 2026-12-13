import { expect, test } from 'bun:test';

import {
  analyzeRuns,
  autoDetect,
  targetFont,
} from '@/features/font-converter/detection';
import { convert, encodings } from '@/features/font-converter/encoding';
import { rebaseDocument } from '@/office/document-plan';
import {
  analyzeDocument,
  planMagicConversion,
} from '@/office/magic-conversion';

function part(name: string, contents: string) {
  return `<pkg:part pkg:name="/word/${name}"><pkg:xmlData>${contents}</pkg:xmlData></pkg:part>`;
}

function packageOf(body: string, extra = '') {
  return `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
    ${part('document.xml', `<w:document><w:body>${body}</w:body></w:document>`)}${extra}
  </pkg:package>`;
}

const auto = {
  source: autoDetect,
  target: 'Unicode',
  font: 'Nirmala UI',
  preserveFormatting: true,
  override: false,
};

test('converts paired engine encodings in both directions with their target family', () => {
  for (const encoding of encodings.slice(1)) {
    const font = targetFont(encoding, false);
    const legacy = convert('தமிழ்', 'Unicode', encoding).text;
    const analysis = analyzeDocument(
      packageOf(`<w:p><w:r><w:t>தமிழ்</w:t></w:r></w:p>`),
      'selection'
    );
    const encoded = planMagicConversion(analysis, {
      ...auto,
      target: encoding,
      font,
    });
    expect(encoded.text).toBe(legacy);
    expect(encoded.converted).toBe(5);
    expect(encoded.xml).toContain(`w:ascii="${font}"`);
    const decoded = planMagicConversion(
      analyzeDocument(encoded.xml, 'selection'),
      auto
    );
    expect(decoded.text).toBe('தமிழ்');
    expect(decoded.xml).toContain('w:cs="Nirmala UI"');
  }
});

test('resolves font slots, style inheritance and theme fonts; converts only matching text', () => {
  const source = packageOf(
    '<w:p><w:pPr><w:pStyle w:val="Derived"/></w:pPr>' +
      '<w:r><w:rPr><w:b/></w:rPr><w:t>j</w:t></w:r>' +
      '<w:r><w:rPr><w:i/></w:rPr><w:t>k</w:t></w:r>' +
      '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>po;</w:t></w:r>' +
      '<w:r><w:rPr><w:rStyle w:val="Latin"/><w:color w:val="00AA00"/></w:rPr><w:t> English </w:t></w:r>' +
      '<w:r><w:t>தமிழ்</w:t></w:r><w:r><w:t> nfs</w:t><w:tab/><w:t>jkpo;</w:t></w:r></w:p>',
    part(
      'styles.xml',
      '<w:styles><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:csTheme="minorBidi"/></w:rPr></w:rPrDefault></w:docDefaults>' +
        '<w:style w:styleId="Base"><w:rPr><w:rFonts w:ascii="Bamini" w:hAnsi="Bamini"/></w:rPr></w:style>' +
        '<w:style w:styleId="Derived"><w:basedOn w:val="Base"/></w:style>' +
        '<w:style w:styleId="Latin"><w:rPr><w:rFonts w:asciiTheme="majorAscii" w:hAnsiTheme="majorHAnsi"/></w:rPr></w:style></w:styles>'
    ) +
      part(
        'theme/theme1.xml',
        '<a:theme><a:fontScheme><a:majorFont><a:latin typeface="Calibri"/></a:majorFont>' +
          '<a:minorFont><a:font script="Taml" typeface="Latha"/></a:minorFont></a:fontScheme></a:theme>'
      )
  );
  const analysis = analyzeDocument(source, 'document');
  const plan = planMagicConversion(analysis, auto);
  expect(analysis.fonts.map(([family]) => family).sort()).toEqual([
    'Bamini',
    'Calibri',
    'Latha',
  ]);
  expect(analysis.distribution).toContainEqual({
    label: 'Bamini',
    evidence: 'inferred',
    count: 10,
  });
  expect(analysis.distribution).toContainEqual({
    label: 'Unknown or ambiguous',
    evidence: 'unknown',
    count: 3,
  });
  expect(analysis.distribution).toContainEqual({
    label: 'Unicode Tamil',
    evidence: 'detected',
    count: 5,
  });
  expect(analysis.distribution).toContainEqual({
    label: 'Latin text',
    evidence: 'inferred',
    count: 7,
  });
  expect(plan.text).toBe('தமிழ் English தமிழ் nfs\tதமிழ்');
  expect([plan.converted, plan.unchanged, plan.skipped, plan.failed]).toEqual([
    10, 15, 3, 0,
  ]);
  expect(plan.xml).toContain('<w:b/></w:rPr><w:t xml:space="preserve">த</w:t>');
  expect(plan.xml).toContain(
    '<w:i/></w:rPr><w:t xml:space="preserve">மி</w:t>'
  );
  expect(plan.xml).toContain(
    '<w:u w:val="single"/></w:rPr><w:t xml:space="preserve">ழ்</w:t>'
  );
  expect(plan.xml).toContain('<w:tab/>');
  expect(plan.xml).toContain('<w:color w:val="00AA00"/>');
  expect(
    planMagicConversion(analysis, { ...auto, preserveFormatting: false }).xml
  ).not.toContain('<w:b/>');
  expect(
    planMagicConversion(analysis, { ...auto, source: 'Tab' }).converted
  ).toBe(0);
  expect(() =>
    rebaseDocument(
      source,
      source.replace('w:ascii="Bamini"', 'w:ascii="Calibri"'),
      plan.xml
    )
  ).toThrow('changed');
});

test('only applies an explicit override to an incorrectly formatted selection', () => {
  const xml = packageOf(
    '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr><w:t>jkpo; தமிழ்</w:t></w:r></w:p>'
  );
  const analysis = analyzeDocument(xml, 'selection');
  expect(
    planMagicConversion(analysis, { ...auto, source: 'Bamini' }).converted
  ).toBe(0);
  const result = planMagicConversion(analysis, {
    ...auto,
    source: 'Bamini',
    override: true,
  });
  expect(result.text).toBe('தமிழ் தமிழ்');
  expect(result.converted).toBe(5);
  expect(result.xml).toContain('<w:rFonts w:ascii="Calibri"/>');
  expect(
    analyzeRuns([{ text: 'nfs', font: 'Bamini', tamilFont: '' }]).ranges[0]
      .evidence
  ).toBe('unknown');
});

test('analyzes a table while blocking replacement of the unsupported range', () => {
  const xml = packageOf(
    '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>தமிழ்</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
  );
  const analysis = analyzeDocument(xml, 'document');
  expect(analysis.total).toBe(5);
  expect(analysis.blocked).toContain('table');
  expect(
    planMagicConversion(analysis, { ...auto, target: 'Bamini' })
  ).toMatchObject({ converted: 0, skipped: 5 });
});
