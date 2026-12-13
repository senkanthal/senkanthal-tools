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
    let notifySelection: (() => void) | undefined;
    const mock = {
      supported: params.has('word'),
      relation: params.has('moved') ? 'After' : 'Equal',
      writes: 0,
      reads: 0,
      text: 'jkpo;',
      moveSelection(text: string) {
        mock.text = text;
        notifySelection?.();
      },
    };
    const xml =
      '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="Bamini"/></w:rPr><w:t>jkpo;</w:t></w:r></w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>';
    const range = {
      get text() {
        return mock.text;
      },
      parentContentControlOrNullObject: { isNullObject: true },
      parentBody: { type: 'MainDoc', load: () => {} },
      load: () => {},
      getOoxml: () => ({
        value:
          ++mock.reads > 1 && params.has('edited')
            ? xml.replace('jkpo;', 'other')
            : xml.replace('jkpo;', mock.text),
      }),
      compareLocationWith: () => ({ value: mock.relation }),
      track: () => {},
      untrack: () => {},
      insertOoxml: (replacement: string) => {
        if (replacement.includes('தமிழ்')) mock.writes++;
      },
    };
    const context = {
      document: {
        getSelection: () =>
          params.has('body') ? { ...range, text: '' } : range,
        body: {
          getRange: () =>
            params.has('slow')
              ? {
                  ...range,
                  text: 'jkpo; jkpo;',
                  getOoxml: () => ({
                    value: xml.replace('jkpo;', 'jkpo; jkpo;'),
                  }),
                }
              : range,
        },
      },
      sync: async () => {
        if (params.has('slow'))
          await new Promise((resolve) => setTimeout(resolve, 80));
      },
    };
    Object.assign(window, {
      mock,
      Office: {
        onReady: async () => ({ host: 'Word' }),
        HostType: { Word: 'Word' },
        EventType: { DocumentSelectionChanged: 'documentSelectionChanged' },
        AsyncResultStatus: { Succeeded: 'succeeded' },
        context: {
          document: {
            addHandlerAsync: (
              _: string,
              handler: () => void,
              callback: (result: { status: string }) => void
            ) => {
              notifySelection = handler;
              callback({ status: 'succeeded' });
            },
            removeHandlerAsync: (
              _: string,
              options: { handler: () => void }
            ) => {
              if (notifySelection === options.handler)
                notifySelection = undefined;
            },
          },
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
  await expect(
    page.getByRole('textbox', { name: 'Conversion preview' })
  ).toHaveValue('தமிழ்');
  await page.getByRole('button', { name: 'Convert', exact: true }).click();
  await expect(page.getByText('The Word selection moved')).toBeVisible();
  const writes = () =>
    page.evaluate(
      () => (window as unknown as { mock: { writes: number } }).mock.writes
    );
  expect(await writes()).toBe(0);
  await page.goto('/?tool=converter&word');
  await page.getByRole('button', { name: 'Convert', exact: true }).click();
  await expect(
    page.getByRole('heading', { name: 'Conversion result' })
  ).toBeVisible();
  expect(await writes()).toBe(1);

  await page.goto('/?tool=converter&word&edited');
  await page.getByRole('button', { name: 'Convert', exact: true }).click();
  await expect(page.getByText('Word text or formatting changed')).toBeVisible();
  expect(await writes()).toBe(0);

  await page.setViewportSize({ width: 260, height: 680 });
  await page.goto('/?tool=converter&word&slow');
  const preview = page.getByRole('textbox', { name: 'Conversion preview' });
  await expect(preview).toHaveValue('தமிழ்');
  const action = page.getByRole('button', { name: 'Convert', exact: true });
  const before = await action.boundingBox();
  await page.evaluate(() =>
    (
      window as unknown as { mock: { moveSelection: (text: string) => void } }
    ).mock.moveSelection('tzf;fk;')
  );
  await expect(page.getByText('Updating Word analysis…')).toBeVisible();
  await expect(preview).toHaveValue('தமிழ்');
  await expect(action).toBeDisabled();
  await expect(preview).toHaveValue('வணக்கம்');
  expect(await action.boundingBox()).toEqual(before);
  const targetFont = page.getByRole('combobox', { name: 'Target font' });
  const previewPositions = async () =>
    Promise.all(
      [preview, targetFont].map((control) =>
        control.evaluate(
          (element) => element.getBoundingClientRect().top + window.scrollY
        )
      )
    );
  const beforeScopeChange = await previewPositions();
  await page.getByRole('button', { name: 'Document body' }).click();
  await expect(page.getByText('Updating Word analysis…')).toBeVisible();
  await expect(preview).toHaveValue('வணக்கம்');
  await expect(
    page.getByRole('table', { name: 'Character distribution' })
  ).toBeVisible();
  expect(await previewPositions()).toEqual(beforeScopeChange);
  await expect(preview).toHaveValue('தமிழ் தமிழ்');
  expect(await previewPositions()).toEqual(beforeScopeChange);
  await page.getByRole('button', { name: 'Selected text' }).click();
  await expect(preview).toHaveValue('வணக்கம்');
  expect(await previewPositions()).toEqual(beforeScopeChange);
  expect(
    await page
      .locator('html')
      .evaluate((el) => getComputedStyle(el).scrollbarGutter)
  ).toBe('stable');
  const scrollbar = () =>
    page.locator('html').evaluate((el) => {
      const thumb = getComputedStyle(el, '::-webkit-scrollbar-thumb');
      return {
        color: thumb.backgroundColor,
        width: getComputedStyle(el, '::-webkit-scrollbar').width,
      };
    });
  const lightScrollbar = await scrollbar();
  expect(lightScrollbar.width).toBe('5px');
  await page.emulateMedia({ colorScheme: 'dark' });
  await expect(page.locator('html')).toHaveClass(/\bdark\b/);
  expect((await scrollbar()).color).not.toBe(lightScrollbar.color);
  const font = page.getByRole('combobox', { name: 'Target font' });
  await font.focus();
  await font.press('Enter');
  await expect(page.getByRole('option', { name: 'Latha' })).toBeVisible();
  await page.getByRole('option', { name: 'Other font…' }).click();
  await expect(
    page.getByRole('textbox', { name: 'Font family' })
  ).toBeVisible();

  await page.setViewportSize({ width: 300, height: 680 });
  await page.goto('/?tool=converter&word&body');
  await expect(
    page.getByRole('heading', { name: 'Content analysis' })
  ).toBeVisible();
  await expect(
    page.getByRole('button', { name: 'Document body' })
  ).toHaveAttribute('aria-pressed', 'true');
  await expect(page.getByText('5 characters eligible')).toBeVisible();
  const convert = page.getByRole('button', { name: 'Convert', exact: true });
  await expect(convert).toBeDisabled();
  await page
    .getByRole('checkbox', {
      name: 'Confirm conversion of the entire document body',
    })
    .click();
  await convert.click();
  await expect(
    page.getByRole('heading', { name: 'Conversion result' })
  ).toBeVisible();
  expect(await writes()).toBe(1);
  await expect(preview).toHaveValue('தமிழ்');
  await expect(convert).toBeDisabled();
  expect(
    await page.locator('body').evaluate((element) => element.scrollWidth)
  ).toBeLessThanOrEqual(300);
});
