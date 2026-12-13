import { expect, test } from '@playwright/test';

test('cold-starts both tools with every non-local request blocked', async ({
  context,
  page,
}) => {
  const origin = 'http://127.0.0.1:3002';
  const externalRequests: string[] = [];
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], {
    origin,
  });
  await context.route('**/*', (route) => {
    const url = new URL(route.request().url());
    if (url.origin === origin) return route.continue();
    externalRequests.push(url.href);
    return route.abort();
  });
  await page.goto(origin);
  await expect(page.getByText('Offline mode.')).toBeVisible();
  await expect(page.locator('script[src*="office.js"]')).toHaveCount(0);
  const model = page.waitForResponse((response) =>
    /\/assets\/model\.q4-.*\.gz$/.test(response.url())
  );
  await page
    .getByRole('textbox', { name: 'Tanglish text' })
    .fill('enna seikiraai');
  await expect(
    page.getByRole('textbox', { name: 'Composed text' })
  ).toHaveValue('என்ன செய்கிறாய்');
  expect((await model).ok()).toBe(true);
  await page.getByRole('button', { name: 'Copy text' }).click();
  await expect
    .poll(() => page.evaluate(() => navigator.clipboard.readText()))
    .toBe('என்ன செய்கிறாய்');

  await page.getByRole('tab', { name: 'Magic Converter' }).click();
  await page.getByRole('textbox', { name: 'Source text' }).fill('jkpo;');
  await expect(
    page.getByRole('textbox', { name: 'Conversion preview' })
  ).toHaveValue('தமிழ்');
  await page.getByRole('button', { name: 'Copy preview' }).click();
  await expect
    .poll(() => page.evaluate(() => navigator.clipboard.readText()))
    .toBe('தமிழ்');
  expect(externalRequests).toEqual([]);
});
