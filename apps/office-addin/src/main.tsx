import { lazy, Suspense, useEffect, useState } from 'react';
import { createRoot } from 'react-dom/client';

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

const FontConverter = lazy(() =>
  import('@/features/font-converter/font-converter').then(
    ({ FontConverter }) => ({
      default: FontConverter,
    })
  )
);

const appearanceItems = [
  { label: 'System', value: 'system' },
  { label: 'Light', value: 'light' },
  { label: 'Dark', value: 'dark' },
] as const;
type Appearance = (typeof appearanceItems)[number]['value'];
const appearanceKey = 'senkanthal-appearance';

function readAppearance(): Appearance {
  try {
    const saved = localStorage.getItem(appearanceKey);
    if (saved === 'light' || saved === 'dark') return saved;
  } catch {
    // Office hosts may restrict storage in embedded panes.
  }
  return 'system';
}

function systemPrefersDark(offline: boolean) {
  const color =
    !offline && typeof Office !== 'undefined'
      ? Office.context?.officeTheme?.bodyBackgroundColor
      : undefined;
  if (!color || !/^#[\da-f]{6}$/i.test(color)) {
    return matchMedia('(prefers-color-scheme: dark)').matches;
  }
  const channels = color
    .slice(1)
    .match(/../g)!
    .map((channel) => parseInt(channel, 16));
  return (
    channels[0] * 0.2126 + channels[1] * 0.7152 + channels[2] * 0.0722 < 128
  );
}

function App({ offline }: { offline: boolean }) {
  const [tool, setTool] = useState(
    new URLSearchParams(location.search).get('tool') === 'converter'
      ? 'converter'
      : 'input'
  );
  const [converterOpened, setConverterOpened] = useState(tool === 'converter');
  const [host, setHost] = useState<OfficeHost | 'unsupported' | null>();
  const [appearance, setAppearance] = useState(readAppearance);

  useEffect(() => {
    const media = matchMedia('(prefers-color-scheme: dark)');
    const apply = () => {
      document.documentElement.classList.toggle(
        'dark',
        appearance === 'dark' ||
          (appearance === 'system' && systemPrefersDark(offline))
      );
    };
    apply();
    media.addEventListener('change', apply);
    window.addEventListener('focus', apply);
    return () => {
      media.removeEventListener('change', apply);
      window.removeEventListener('focus', apply);
    };
  }, [appearance, offline, host]);

  useEffect(() => {
    if (!offline) void getOfficeHost().then(setHost, () => setHost(null));
  }, [offline]);

  const notice = offline
    ? 'Offline mode. Copy the result into Word or another application.'
    : host === undefined
      ? 'Connecting to Word…'
      : host === null
        ? 'Open the add-in in Word to work with a document.'
        : host === 'unsupported'
          ? 'This Word version does not support WordApi 1.3. You can still paste and convert text here.'
          : null;
  const documentHost = typeof host === 'object' ? host : null;

  return (
    <Tabs
      className="min-h-screen gap-0"
      value={tool}
      onValueChange={(value) => {
        if (value !== 'input' && value !== 'converter') return;
        setTool(value);
        if (value === 'converter') setConverterOpened(true);
      }}
    >
      <header className="border-b bg-card">
        <div className="mx-auto max-w-pane px-3">
          <div className="flex items-center justify-between gap-2 py-3">
            <div className="flex min-w-0 items-center gap-2">
              <img
                src="./icons/senkanthal-32.png"
                alt=""
                width="24"
                height="24"
                className="shrink-0"
              />
              <h1 className="text-sm font-semibold">Senkanthal Tools</h1>
            </div>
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
          </div>
          <TabsList variant="line" aria-label="Tamil tools">
            <TabsTrigger value="input">Tamil Input</TabsTrigger>
            <TabsTrigger value="converter">Font Converter</TabsTrigger>
          </TabsList>
        </div>
      </header>
      <main className="mx-auto w-full max-w-pane p-3">
        {notice && (
          <Alert role="status" className="mb-3 bg-muted">
            <AlertDescription>{notice}</AlertDescription>
          </Alert>
        )}
        <TabsContent value="input" keepMounted>
          <TamilInput host={documentHost} />
        </TabsContent>
        <TabsContent value="converter" keepMounted>
          {converterOpened && (
            <Suspense
              fallback={<p role="status">Loading the font converter…</p>}
            >
              <FontConverter host={documentHost} />
            </Suspense>
          )}
        </TabsContent>
      </main>
    </Tabs>
  );
}

const root = document.getElementById('root')!;
createRoot(root).render(<App offline={root.dataset.mode === 'offline'} />);
