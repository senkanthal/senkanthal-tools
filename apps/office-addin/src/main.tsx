import { lazy, Suspense, useEffect, useLayoutEffect, useState } from 'react';
import { createRoot } from 'react-dom/client';

import { PaneSkeleton } from '@/components/pane-skeleton';
import { Alert, AlertDescription } from '@/components/ui/alert';
import {
  Select,
  SelectContent,
  SelectGroup,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from '@/components/ui/select';
import { Tabs, TabsContent, TabsList, TabsTrigger } from '@/components/ui/tabs';
import { TamilInput } from '@/features/tamil-input/tamil-input';
import { getOfficeHost, type OfficeHost } from '@/office/office-host';

import '@/styles.css';

const PasteConverter = lazy(() =>
  import('@/features/font-converter/font-converter').then(
    ({ PasteConverter }) => ({
      default: PasteConverter,
    })
  )
);

const MagicConverter = lazy(() =>
  import('@/features/font-converter/magic-converter').then(
    ({ MagicConverter }) => ({
      default: MagicConverter,
    })
  )
);

const panes = {
  input: { title: 'Tamil Input', icon: 'tamil-input' },
  converter: { title: 'Magic Converter', icon: 'magic-converter' },
  settings: { title: 'Settings', icon: 'settings' },
};

const appearanceItems = [
  { label: 'System', value: 'system' },
  { label: 'Light', value: 'light' },
  { label: 'Dark', value: 'dark' },
] as const;
type Appearance = (typeof appearanceItems)[number]['value'];
const appearanceKey = 'senkanthal-appearance';
const officeThemeKey = 'senkanthal-office-theme';

function readAppearance(): Appearance | undefined {
  try {
    const saved = localStorage.getItem(appearanceKey);
    if (saved === 'light' || saved === 'dark') return saved;
  } catch {
    return undefined;
  }
  return 'system';
}

function officePrefersDark() {
  const theme = Office.context.officeTheme;
  if (typeof theme?.isDarkTheme === 'boolean') return theme.isDarkTheme;
  const color = theme?.bodyBackgroundColor;
  if (!color || !/^#[\da-f]{6}$/i.test(color)) return;
  const channels = color
    .slice(1)
    .match(/../g)!
    .map((channel) => parseInt(channel, 16));
  return (
    channels[0] * 0.2126 + channels[1] * 0.7152 + channels[2] * 0.0722 < 128
  );
}

function App({ offline }: { offline: boolean }) {
  const requested = offline
    ? null
    : new URLSearchParams(location.search).get('tool');
  const pane =
    requested === 'converter' ||
    requested === 'input' ||
    requested === 'settings'
      ? panes[requested]
      : undefined;
  const dedicated = pane !== undefined;
  const [tool, setTool] = useState(
    requested === 'converter' ? 'converter' : 'input'
  );
  const [host, setHost] = useState<OfficeHost | 'unsupported' | null>();
  const [appearance, setAppearance] = useState(
    () => readAppearance() ?? 'system'
  );

  useLayoutEffect(() => {
    const root = document.documentElement;
    const media = matchMedia('(prefers-color-scheme: dark)');
    const apply = (setting = appearance) => {
      const wordDark =
        !offline && host != null && typeof Office !== 'undefined'
          ? officePrefersDark()
          : undefined;
      if (wordDark !== undefined) {
        try {
          localStorage.setItem(officeThemeKey, wordDark ? 'dark' : 'light');
        } catch {
          // Use Word's live theme even when storage is unavailable.
        }
      }
      const cached =
        !offline && host === undefined
          ? root.dataset.cachedOfficeTheme
          : undefined;
      const systemDark =
        wordDark ?? (cached ? cached === 'dark' : media.matches);
      root.classList.toggle(
        'dark',
        setting === 'dark' || (setting === 'system' && systemDark)
      );
      root.dataset.themeReady = '';
      delete root.dataset.starting;
    };
    const syncAppearance = () => {
      const saved = readAppearance();
      if (saved) setAppearance(saved);
      apply(saved);
    };
    const syncStorage = (event: StorageEvent) => {
      if (event.key === appearanceKey || event.key === null) syncAppearance();
    };
    const syncSystem = () => apply();
    apply();
    window.addEventListener('storage', syncStorage);
    media.addEventListener('change', syncSystem);
    window.addEventListener('focus', syncAppearance);
    return () => {
      media.removeEventListener('change', syncSystem);
      window.removeEventListener('storage', syncStorage);
      window.removeEventListener('focus', syncAppearance);
    };
  }, [appearance, offline, host]);

  useEffect(() => {
    if (!offline) void getOfficeHost().then(setHost, () => setHost(null));
  }, [offline]);

  const notice = offline
    ? 'Offline mode. Copy the result into Word or another application.'
    : host === null
      ? 'Open the add-in in Word to work with a document.'
      : host === 'unsupported'
        ? 'This Word version does not support WordApi 1.3. You can still paste and convert text here.'
        : null;
  const connecting = !offline && host === undefined;
  const documentHost = typeof host === 'object' ? host : null;

  const content = (
    <>
      <header className="border-b bg-card">
        <div className="mx-auto max-w-pane px-3">
          <div className="flex min-h-12 items-center justify-between gap-2 py-2">
            <div className="flex min-w-0 items-center gap-2">
              <img
                src={`./icons/${pane?.icon ?? 'senkanthal'}-32.png`}
                alt=""
                width="24"
                height="24"
                className="shrink-0"
              />
              <h1 className="text-sm font-semibold">
                {pane?.title ?? 'Senkanthal Tools'}
              </h1>
            </div>
            {(requested !== 'converter' || (!connecting && !documentHost)) && (
              <Select
                items={appearanceItems}
                value={appearance}
                onValueChange={(value) => {
                  if (!value) return;
                  setAppearance(value);
                  try {
                    localStorage.setItem(appearanceKey, value);
                  } catch {
                    // The appearance still applies for the current session.
                  }
                }}
              >
                <SelectTrigger size="sm" aria-label="Appearance">
                  <SelectValue />
                </SelectTrigger>
                <SelectContent align="end" alignItemWithTrigger={false}>
                  <SelectGroup>
                    {appearanceItems.map(({ label, value }) => (
                      <SelectItem key={value} value={value}>
                        {label}
                      </SelectItem>
                    ))}
                  </SelectGroup>
                </SelectContent>
              </Select>
            )}
          </div>
          {!dedicated && (
            <TabsList variant="line" aria-label="Tamil tools">
              <TabsTrigger value="input">Tamil Input</TabsTrigger>
              <TabsTrigger value="converter">Magic Converter</TabsTrigger>
            </TabsList>
          )}
        </div>
      </header>
      <main
        className={
          requested === 'converter'
            ? 'mx-auto w-full max-w-pane px-3 pb-3'
            : 'mx-auto w-full max-w-pane p-3'
        }
      >
        {connecting ? (
          <PaneSkeleton tool={requested ?? tool} />
        ) : requested === 'settings' ? (
          <p className="text-sm text-muted-foreground">
            System follows the Office theme when available. Light and Dark
            override it for Senkanthal panes.
          </p>
        ) : (
          <>
            {notice && (
              <Alert role="status" className="mb-3 bg-muted">
                <AlertDescription>{notice}</AlertDescription>
              </Alert>
            )}
            {dedicated && tool === 'input' && (
              <TamilInput host={documentHost} />
            )}
            {!dedicated && (
              <TabsContent value="input" keepMounted>
                <TamilInput host={documentHost} />
              </TabsContent>
            )}
            {tool === 'converter' && (
              <Suspense fallback={<PaneSkeleton tool="converter" />}>
                {dedicated ? (
                  documentHost ? (
                    <MagicConverter host={documentHost} />
                  ) : (
                    host !== undefined && <PasteConverter />
                  )
                ) : (
                  <TabsContent value="converter">
                    {documentHost ? (
                      <MagicConverter host={documentHost} />
                    ) : (
                      (offline || host !== undefined) && <PasteConverter />
                    )}
                  </TabsContent>
                )}
              </Suspense>
            )}
          </>
        )}
      </main>
    </>
  );
  return dedicated ? (
    content
  ) : (
    <Tabs
      className="min-h-screen gap-0"
      value={tool}
      onValueChange={(value) => {
        if (value === 'input' || value === 'converter') setTool(value);
      }}
    >
      {content}
    </Tabs>
  );
}

const root = document.getElementById('root')!;
createRoot(root).render(<App offline={root.dataset.mode === 'offline'} />);
