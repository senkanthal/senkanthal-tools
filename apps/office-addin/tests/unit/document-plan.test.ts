import { expect, test } from 'bun:test';

import { planDocument, rebaseDocument } from '@/office/document-plan';
import { convert } from '@/features/font-converter/encoding';

function packageOf(body: string, extra = '') {
  return `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document><w:body>${body}</w:body></w:document></pkg:xmlData></pkg:part>${extra}
  </pkg:package>`;
}

const transform = (text: string) => convert(text, 'Bamini', 'Unicode');

test('converts a legacy sequence across equally formatted runs and retains heading and run properties', () => {
  const format =
    '<w:rPr><w:b/><w:i/><w:u w:val="single"/><w:sz w:val="28"/><w:color w:val="00B000"/></w:rPr>';
  const source = packageOf(
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r>${format}<w:t>jkp</w:t></w:r><w:r>${format}<w:t>o;</w:t></w:r></w:p>`
  );
  const result = planDocument(source, 'selection', transform, 'Nirmala UI');
  expect(result.text).toBe('தமிழ்');
  expect(result.changed).toBe(1);
  expect(result.xml).toContain('<w:pStyle w:val="Heading1"/>');
  expect(result.xml).toContain('<w:color w:val="00B000"/>');
  expect(result.xml).toContain('w:cs="Nirmala UI"');
});

test('rejects unsupported structures and formatting boundaries before editing', () => {
  for (const body of [
    '<w:tbl/>',
    '<w:sdt/>',
    '<w:p><w:hyperlink/></w:p>',
    '<w:p><w:r><w:t>jkp</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>o;</w:t></w:r></w:p>',
  ])
    expect(() =>
      planDocument(packageOf(body), 'document', transform)
    ).toThrow();
  expect(() =>
    planDocument(
      packageOf('<w:p/>', '<w:documentProtection w:enforcement="1"/>'),
      'document',
      transform
    )
  ).toThrow('protected');
  expect(() =>
    planDocument(
      packageOf('<w:p/>', '<pkg:part pkg:name="/word/header1.xml"/>'),
      'document',
      transform
    )
  ).toThrow('smaller selections');
  expect(() =>
    planDocument(' '.repeat(5_000_001), 'document', transform)
  ).toThrow('5 MB');
});

test('prepares a large, flat range without deleting unchanged paragraphs', () => {
  const source = packageOf(
    '<w:p><w:r><w:t>jkpo;</w:t></w:r></w:p>'.repeat(400) + '<w:p/>'
  );
  const result = planDocument(source, 'document', transform);
  expect([result.changed, result.unchanged]).toEqual([400, 1]);
});

test('keeps fresh package metadata and rejects changed text or formatting', () => {
  const source = packageOf(
    '<w:p w:rsidR="1111"><w:r><w:t>jkpo;</w:t></w:r></w:p>'
  );
  const plan = planDocument(source, 'selection', transform);
  const current = source
    .replace('1111', '2222')
    .replace(
      '</pkg:package>',
      '<pkg:part pkg:name="/fresh-marker"/></pkg:package>'
    );
  const merged = rebaseDocument(source, current, plan.xml);
  expect(merged).toContain('தமிழ்');
  expect(merged).toContain('/fresh-marker');
  expect(() =>
    rebaseDocument(source, current.replace('jkpo;', 'other'), plan.xml)
  ).toThrow('changed');
  expect(() =>
    rebaseDocument(
      source,
      current.replace('<w:t>', '<w:rPr><w:b/></w:rPr><w:t>'),
      plan.xml
    )
  ).toThrow('changed');
});
