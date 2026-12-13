import { expect, test } from '@playwright/test';

test('checks the Word requirement set and protects a moved selection', async ({
  page,
}) => {
  await page.route(
    'https://appsforoffice.microsoft.com/**/office.js',
    (route) =>
      route.fulfill({ contentType: 'application/javascript', body: '' })
  );
  await page.addInitScript(() => {
    const params = new URLSearchParams(location.search);
    const mock = {
      supported: params.has('word'),
      relation: params.has('moved') ? 'After' : 'Equal',
      writes: 0,
    };
    const xml =
      '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document><w:body><w:p><w:r><w:t>jkpo;</w:t></w:r></w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>';
    const range = {
      text: 'jkpo;',
      parentContentControlOrNullObject: { isNullObject: true },
      parentBody: { type: 'MainDoc', load: () => {} },
      load: () => {},
      getOoxml: () => ({ value: xml }),
      compareLocationWith: () => ({ value: mock.relation }),
      track: () => {},
      untrack: () => {},
      insertOoxml: (replacement: string) => {
        if (replacement.includes('தமிழ்')) mock.writes++;
      },
    };
    const context = {
      document: { getSelection: () => range },
      sync: async () => {},
    };
    Object.assign(window, {
      mock,
      Office: {
        onReady: async () => ({ host: 'Word' }),
        HostType: { Word: 'Word' },
        context: {
          requirements: {
            isSetSupported: (api: string, version: string) =>
              api === 'WordApi' && version === '1.3' && mock.supported,
          },
        },
      },
      Word: {
        BodyType: { mainDoc: 'MainDoc' },
        LocationRelation: { equal: 'Equal' },
        InsertLocation: { replace: 'Replace' },
        run: (...args: ((value: typeof context) => Promise<void>)[]) =>
          args.at(-1)?.(context),
      },
    });
  });
  await page.goto('/?tool=converter');
  await expect(
    page.getByText('This Word version does not support WordApi 1.3')
  ).toBeVisible();
  await page.goto('/?tool=converter&word&moved');
  await page.getByRole('button', { name: 'Load selection' }).click();
  await expect(
    page.getByRole('textbox', { name: 'Conversion preview' })
  ).toHaveValue('தமிழ்');
  await page.getByRole('button', { name: 'Convert selection' }).click();
  await expect(page.getByText('The Word selection moved')).toBeVisible();
  const writes = () =>
    page.evaluate(
      () => (window as unknown as { mock: { writes: number } }).mock.writes
    );
  expect(await writes()).toBe(0);
  await page.goto('/?tool=converter&word');
  await page.getByRole('button', { name: 'Load selection' }).click();
  await page.getByRole('button', { name: 'Convert selection' }).click();
  await expect(page.getByText('Converted text in Word.')).toBeVisible();
  expect(await writes()).toBe(1);
});
