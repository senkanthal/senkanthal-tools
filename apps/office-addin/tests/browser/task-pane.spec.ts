import { expect, test } from '@playwright/test';

test.beforeEach(async ({ page }) => {
  await page.route(
    'https://appsforoffice.microsoft.com/**/office.js',
    (route) =>
      route.fulfill({
        contentType: 'application/javascript',
        body: 'window.Office = {onReady: async () => ({host:null}),HostType:{Word:"Word"}};',
      })
  );
});

test('runs the real model in a narrow pane and selects English via the keyboard', async ({
  page,
}) => {
  await page.setViewportSize({ width: 320, height: 660 });
  await page.goto('/');
  const input = page.getByRole('textbox', { name: 'Tanglish text' });
  const output = page.getByRole('textbox', { name: 'Composed text' });
  await expect(page.locator('html')).not.toHaveClass(/\bdark\b/);
  await expect(page.getByRole('main')).toHaveCSS(
    'padding-inline-start',
    '12px'
  );
  await expect(input).toHaveCSS('resize', 'vertical');
  const coldStart = performance.now();
  await input.fill('vanakkam');
  await input.fill('enna');
  await expect(output).toHaveValue('என்ன');
  const coldMs = performance.now() - coldStart;
  await input.press('Alt+ArrowUp');
  await input.press('Alt+Enter');
  await expect(output).toHaveValue('enna');
  await input.press('End');
  await input.press('!');
  await expect(output).toHaveValue('enna!');
  const warmStart = performance.now();
  await input.fill('enna enna');
  await expect(output).toHaveValue('enna என்ன');
  const warmMs = performance.now() - warmStart;
  const navigation = await page.evaluate(() => {
    const entry = performance.getEntriesByType(
      'navigation'
    )[0] as PerformanceNavigationTiming;
    return entry.domContentLoadedEventEnd - entry.startTime;
  });
  console.log(
    `Chromium localhost timings (ms) navigation=${navigation.toFixed(0)} cold=${coldMs.toFixed(0)} warm=${warmMs.toFixed(0)}`
  );
  expect(
    await page.locator('body').evaluate((element) => element.scrollWidth)
  ).toBeLessThanOrEqual(320);
});

test('opens the requested module and converts in a desktop dark pane', async ({
  page,
}) => {
  await page.emulateMedia({ colorScheme: 'dark' });
  await page.setViewportSize({ width: 1000, height: 720 });
  await page.goto('/?tool=converter');
  await expect(page.locator('html')).toHaveClass(/\bdark\b/);
  await expect(
    page.getByRole('heading', { name: 'Magic Converter' })
  ).toBeVisible();
  await expect(page.getByRole('main')).toHaveCSS('max-width', '680px');
  await expect(page.getByRole('banner')).toHaveCSS('border-top-width', '0px');
  await expect(page.getByRole('banner')).toHaveCSS(
    'border-bottom-width',
    '1px'
  );
  const source = page.getByRole('combobox', { name: 'Source encoding' });
  await source.focus();
  await source.press('Enter');
  await expect(page.getByRole('listbox')).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(source).toBeFocused();
  await expect(
    page.getByRole('combobox', { name: 'Target encoding' })
  ).toBeVisible();
  await page.getByRole('textbox', { name: 'Source text' }).fill('jkpo;');
  await expect(
    page.getByRole('textbox', { name: 'Conversion preview' })
  ).toHaveValue('தமிழ்');
  await page.getByRole('button', { name: 'Swap' }).click();
  await page.getByRole('textbox', { name: 'Source text' }).fill('தமிழ்');
  await expect(
    page.getByRole('textbox', { name: 'Conversion preview' })
  ).toHaveValue('jkpo;');
  const hostNotice = page.getByText('Open the add-in in Word');
  await expect(hostNotice).toBeVisible();
  const noticeColors = await hostNotice.evaluate((element) => {
    const style = getComputedStyle(element);
    const probe = element.appendChild(document.createElement('span'));
    probe.style.color = 'var(--muted-foreground)';
    probe.style.backgroundColor = 'var(--muted)';
    const expected = getComputedStyle(probe);
    const mutedForeground = expected.color;
    const mutedBackground = expected.backgroundColor;
    probe.remove();
    return {
      foreground: style.color,
      background: getComputedStyle(element.closest('[data-slot="alert"]')!)
        .backgroundColor,
      mutedForeground,
      mutedBackground,
    };
  });
  expect(noticeColors.foreground).toBe(noticeColors.mutedForeground);
  expect(noticeColors.background).toBe(noticeColors.mutedBackground);

  const appearance = page.getByRole('combobox', { name: 'Appearance' });
  await appearance.click();
  await page.getByRole('option', { name: 'Light' }).click();
  await expect(page.locator('html')).not.toHaveClass(/\bdark\b/);
  await page.reload();
  await expect(appearance).toHaveText(/Light/);
  await expect(page.locator('html')).not.toHaveClass(/\bdark\b/);
  await appearance.click();
  await page.getByRole('option', { name: 'System' }).click();
  await expect(page.locator('html')).toHaveClass(/\bdark\b/);
});

test('shows a different header icon for each ribbon pane', async ({ page }) => {
  for (const [pane, title, icon] of [
    ['input', 'Tamil Input', 'tamil-input'],
    ['converter', 'Magic Converter', 'magic-converter'],
    ['settings', 'Settings', 'settings'],
  ]) {
    await page.goto('/?tool=' + pane);
    await expect(page.getByRole('heading', { name: title })).toBeVisible();
    const image = page.getByRole('banner').locator('img');
    await expect(image).toHaveAttribute('src', './icons/' + icon + '-32.png');
    await expect
      .poll(() =>
        image.evaluate((element: HTMLImageElement) => element.naturalWidth)
      )
      .toBe(32);
  }
});

test('reports failed asset loading and retries successfully', async ({
  page,
}) => {
  await page.route('**/model.q4-*.gz', (route) => route.abort());
  await page.goto('/');
  await page.getByRole('textbox', { name: 'Tanglish text' }).fill('enna');
  await expect(page.getByText('The Tamil model could not load')).toBeVisible();
  await page.unroute('**/model.q4-*.gz');
  await page.getByRole('button', { name: 'Retry' }).click();
  await expect(
    page.getByRole('textbox', { name: 'Composed text' })
  ).toHaveValue('என்ன');
});

test('paints the pane theme before Office.js and hands off to the live Word theme', async ({
  page,
}) => {
  const officeScript = 'https://appsforoffice.microsoft.com/**/office.js';
  await page.unroute(officeScript);
  await page.emulateMedia({ colorScheme: 'light' });
  await page.addInitScript(() => {
    localStorage.setItem('senkanthal-office-theme', 'dark');
  });
  let releaseOffice!: () => void;
  const officePaused = new Promise<void>((resolve) => {
    releaseOffice = resolve;
  });
  await page.route(officeScript, async (route) => {
    await officePaused;
    await route.fulfill({
      contentType: 'application/javascript',
      body: 'window.Office = {onReady: async () => ({host:"Word"}), HostType:{Word:"Word"}, context:{officeTheme:{isDarkTheme:false}}};',
    });
  });
  const html = page.locator('html');
  await page.goto('/?tool=settings', { waitUntil: 'commit' });
  try {
    await expect(html).toHaveClass(/\bdark\b/);
    await expect(html).toHaveCSS('color-scheme', 'dark');
    await expect(html).toHaveCSS('background-color', 'oklch(0.193 0.013 20)');
    await expect(html).toHaveAttribute('data-starting', '');
    await expect(page.getByRole('main')).toHaveCount(0);
  } finally {
    releaseOffice();
  }
  await expect(page.getByText('System follows the Office theme')).toBeVisible();
  await expect(html).toHaveCSS('color-scheme', 'light');
  await expect(html).not.toHaveAttribute('data-starting', '');
  expect(
    await page.evaluate(() => localStorage.getItem('senkanthal-office-theme'))
  ).toBe('light');
});
