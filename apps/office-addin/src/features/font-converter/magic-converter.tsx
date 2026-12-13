import { ArrowRightLeft, RotateCw } from 'lucide-react';
import { useEffect, useMemo, useRef, useState } from 'react';

import { Alert, AlertDescription } from '@/components/ui/alert';
import { Button } from '@/components/ui/button';
import { Checkbox } from '@/components/ui/checkbox';
import {
  Field,
  FieldDescription,
  FieldGroup,
  FieldLabel,
} from '@/components/ui/field';
import { Input } from '@/components/ui/input';
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from '@/components/ui/table';
import { Switch } from '@/components/ui/switch';
import { ToggleGroup, ToggleGroupItem } from '@/components/ui/toggle-group';
import { Skeleton } from '@/components/ui/skeleton';
import { Textarea } from '@/components/ui/textarea';
import { autoDetect, targetFont } from '@/features/font-converter/detection';
import { encodings } from '@/features/font-converter/encoding';
import { ConverterSelect } from '@/features/font-converter/font-converter';
import {
  analyzeDocument,
  planMagicConversion,
} from '@/office/magic-conversion';
import type { OfficeHost, Scope } from '@/office/office-host';

const sourceItems = [
  { value: autoDetect, label: 'Auto Detect' },
  ...encodings.map((value) => ({ value, label: value })),
];
const customFont = 'custom';
const segmentColors = [
  'bg-primary',
  'bg-muted-foreground',
  'bg-foreground',
  'bg-input',
];
const number = new Intl.NumberFormat();
const percent = new Intl.NumberFormat(undefined, {
  style: 'percent',
  maximumFractionDigits: 1,
});

type Analysis = ReturnType<typeof analyzeDocument>;
type Summary = Pick<
  ReturnType<typeof planMagicConversion>,
  'converted' | 'unchanged' | 'skipped' | 'failed'
>;
type Reading = {
  revision: number;
  scope: Scope;
  snapshot: Awaited<ReturnType<OfficeHost['read']>>;
  analysis?: Analysis;
};

function Distribution({
  analysis,
  eligible,
  current,
}: {
  analysis: Analysis;
  eligible: number;
  current: boolean;
}) {
  const details = analysis.distribution.map((row, index) => ({
    ...row,
    color:
      row.evidence === 'unknown'
        ? 'bg-warning'
        : segmentColors[index % segmentColors.length],
    fraction: row.count / analysis.total,
  }));
  return (
    <section
      aria-labelledby="analysis-heading"
      className="flex flex-col gap-2 border-y py-3"
    >
      <div className="flex flex-wrap items-baseline justify-between gap-x-3">
        <h2 id="analysis-heading" className="text-sm font-semibold">
          Content analysis
        </h2>
        <span className="text-xs text-muted-foreground">
          {number.format(analysis.total)} characters
        </span>
      </div>
      {analysis.total > 0 && (
        <>
          <div
            aria-hidden="true"
            className="flex h-2 overflow-hidden rounded-full bg-muted"
          >
            {details.map((row) => (
              <span
                key={row.label}
                className={'motion-safe:transition-[width] ' + row.color}
                style={{ width: row.fraction * 100 + '%' }}
              />
            ))}
          </div>
          <Table
            aria-label="Character distribution"
            className="table-fixed text-xs"
          >
            <TableHeader>
              <TableRow>
                <TableHead className="h-6 px-0">Content</TableHead>
                <TableHead className="h-6 w-14 px-1 text-right">
                  Count
                </TableHead>
                <TableHead className="h-6 w-14 px-0 text-right">
                  Share
                </TableHead>
              </TableRow>
            </TableHeader>
            <TableBody>
              {details.map((row) => (
                <TableRow key={row.label}>
                  <TableCell className="px-0 py-1 whitespace-normal">
                    <span
                      aria-hidden="true"
                      className={
                        'mr-1 inline-block size-2 rounded-full ' + row.color
                      }
                    />
                    {row.label}{' '}
                    <span className="text-muted-foreground">
                      · {row.evidence}
                    </span>
                  </TableCell>
                  <TableCell className="px-1 py-1 text-right tabular-nums">
                    {number.format(row.count)}
                  </TableCell>
                  <TableCell
                    className="px-0 py-1 text-right text-muted-foreground
                      tabular-nums"
                  >
                    {percent.format(row.fraction)}
                  </TableCell>
                </TableRow>
              ))}
            </TableBody>
          </Table>
        </>
      )}
      <p className="text-xs wrap-anywhere text-muted-foreground">
        <strong>Fonts</strong>{' '}
        {analysis.fonts.map(([family]) => family).join(', ') ||
          'No font metadata available'}
      </p>
      <p className="text-sm font-medium" role="status">
        {number.format(eligible)} characters{' '}
        {current ? 'eligible' : 'in last preview'}
      </p>
      {details.some((row) => row.evidence === 'inferred') && (
        <p className="text-xs text-muted-foreground">
          Legacy encodings are inferred from font metadata and mapping checks.
          Latin and legacy characters can overlap.
        </p>
      )}
    </section>
  );
}

export function MagicConverter({ host }: { host: OfficeHost }) {
  const [requestedScope, setScope] = useState<Scope>();
  const [refresh, setRefresh] = useState(0);
  const revision = useRef(0);
  const [lastScope, setLastScope] = useState<Scope>('selection');
  const [loading, setLoading] = useState(true);
  const [previewUsed, setPreviewUsed] = useState(false);
  const [source, setSource] = useState(autoDetect);
  const [target, setTarget] = useState('Unicode');
  const [fontChoice, setFontChoice] = useState<string>();
  const [customFamily, setCustomFamily] = useState('');
  const [preserveFormatting, setPreserve] = useState(true);
  const [override, setOverride] = useState(false);
  const [reading, setReading] = useState<Reading>();
  const [confirmed, setConfirmed] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const [summary, setSummary] = useState<Summary>();
  const mac =
    typeof Office !== 'undefined' &&
    Boolean(Office.PlatformType) &&
    Office.context?.platform === Office.PlatformType.Mac;
  const defaultFont = targetFont(target, mac);
  const selectedFont = fontChoice ?? (defaultFont || customFont);
  const font = selectedFont === customFont ? customFamily : selectedFont;
  const matchingFonts =
    target === 'Unicode'
      ? ['Nirmala UI', 'Latha', 'Vijaya', 'Tamil Sangam MN']
      : target === 'Stmzh' || target === 'StmzhAnsi'
        ? ['STMZH - 170']
        : [];
  const fontItems = [
    ...[...new Set([defaultFont, ...matchingFonts])]
      .filter(Boolean)
      .map((family) => ({ value: family, label: family })),
    { value: customFont, label: 'Other font…' },
  ];
  const scope = requestedScope ?? lastScope;
  const previewScope = reading?.scope ?? scope;

  useEffect(() => {
    let cancelled = false;
    const expected = revision.current;
    async function read() {
      let scope = requestedScope ?? 'selection';
      let snapshot = await host.read(scope, true);
      if (cancelled || expected !== revision.current) return;
      if (!requestedScope && !snapshot.text.trim()) {
        scope = 'document';
        snapshot = await host.read(scope, true);
      }
      if (!cancelled && expected === revision.current) {
        setLastScope(scope);
        setReading({
          revision: expected,
          scope,
          snapshot,
          analysis: snapshot.xml
            ? analyzeDocument(snapshot.xml, scope)
            : undefined,
        });
        setPreviewUsed(false);
        setOverride(false);
        setLoading(false);
      }
    }
    void read().catch((cause: unknown) => {
      if (!cancelled && expected === revision.current) {
        setLoading(false);
        setError(
          cause instanceof Error
            ? cause.message
            : 'Word could not read this range.'
        );
      }
    });
    return () => {
      cancelled = true;
    };
  }, [host, requestedScope, refresh]);

  useEffect(() => {
    if (scope !== 'selection' || busy) return;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const unsubscribe = host.onSelectionChange(() => {
      revision.current++;
      setLoading(true);
      setError('');
      setConfirmed(false);
      setSummary(undefined);
      clearTimeout(timer);
      timer = setTimeout(() => {
        setScope('selection');
        setRefresh((value) => value + 1);
      }, 150);
    });
    return () => {
      clearTimeout(timer);
      unsubscribe();
    };
  }, [host, scope, busy]);

  const plan = useMemo(
    () =>
      reading?.analysis &&
      planMagicConversion(reading.analysis, {
        source,
        target,
        font,
        preserveFormatting,
        override: override && reading.scope === 'selection',
      }),
    [reading, source, target, font, preserveFormatting, override]
  );
  const candidates =
    reading?.analysis?.distribution
      .map((row) => (row.label === 'Unicode Tamil' ? 'Unicode' : row.label))
      .filter(
        (encoding) => encodings.includes(encoding) && encoding !== target
      ) ?? [];
  const swapSource =
    source !== autoDetect
      ? source
      : candidates.length === 1
        ? candidates[0]
        : undefined;
  const eligible =
    loading || busy || error || previewUsed ? 0 : (plan?.converted ?? 0);
  const previewStatus = busy
    ? 'Applying conversion in Word…'
    : loading
      ? 'Updating Word analysis…'
      : reading && (previewUsed || error)
        ? 'Previous preview'
        : '';

  function resetConfirmation() {
    setConfirmed(false);
    setSummary(undefined);
  }

  function reload(nextScope: Scope = scope) {
    revision.current++;
    setScope(nextScope);
    setLoading(true);
    setError('');
    resetConfirmation();
    setRefresh((value) => value + 1);
  }

  async function apply() {
    if (
      !reading ||
      reading.revision !== revision.current ||
      !plan ||
      !eligible ||
      busy ||
      (scope === 'document' && !confirmed)
    )
      return;
    setBusy(true);
    setPreviewUsed(true);
    setError('');
    setConfirmed(false);
    setSummary(undefined);
    try {
      await host.replace(scope, reading.snapshot, plan.xml);
      setSummary({
        converted: plan.converted,
        unchanged: plan.unchanged,
        skipped: plan.skipped,
        failed: 0,
      });
    } catch (cause) {
      setError(
        cause instanceof Error
          ? cause.message
          : 'Word could not apply the conversion.'
      );
      setSummary({
        converted: 0,
        unchanged: plan.unchanged,
        skipped: plan.skipped,
        failed: plan.converted,
      });
    } finally {
      setBusy(false);
    }
  }

  return (
    <FieldGroup className="gap-2">
      <div
        className="sticky top-0 z-10 flex flex-col gap-1.5 border-b
          bg-background py-2"
      >
        <Field className="gap-1">
          <FieldLabel id="conversion-scope">Conversion scope</FieldLabel>
          <div className="flex items-center gap-1.5">
            <ToggleGroup
              aria-labelledby="conversion-scope"
              variant="outline"
              size="sm"
              spacing={0}
              value={[scope]}
              disabled={busy}
              onValueChange={([next]) => {
                if (next === 'selection' || next === 'document') reload(next);
              }}
            >
              <ToggleGroupItem value="selection">Selected text</ToggleGroupItem>
              <ToggleGroupItem value="document">Document body</ToggleGroupItem>
            </ToggleGroup>
            <Button
              size="icon-sm"
              variant="outline"
              disabled={busy}
              onClick={() => reload()}
              title="Refresh analysis"
              aria-label="Refresh analysis"
            >
              <RotateCw aria-hidden="true" />
            </Button>
          </div>
        </Field>
        <FieldGroup
          className="grid grid-cols-[minmax(0,1fr)_auto_minmax(0,1fr)] items-end
            gap-1.5"
        >
          <ConverterSelect
            id="source-encoding"
            label="Source encoding"
            items={sourceItems}
            value={source}
            disabled={busy}
            onChange={(value) => {
              setSource(value);
              setOverride(false);
              resetConfirmation();
            }}
          />
          <Button
            size="icon"
            variant="outline"
            disabled={busy || !swapSource || swapSource === target}
            aria-label="Swap source and target"
            title={
              swapSource
                ? 'Swap source and target'
                : 'Choose a source encoding to swap'
            }
            onClick={() => {
              if (!swapSource) return;
              setSource(target);
              setTarget(swapSource);
              setFontChoice(undefined);
              setOverride(false);
              resetConfirmation();
            }}
          >
            <ArrowRightLeft aria-hidden="true" />
          </Button>
          <ConverterSelect
            id="target-encoding"
            label="Target encoding"
            value={target}
            disabled={busy}
            onChange={(value) => {
              setTarget(value);
              setFontChoice(undefined);
              resetConfirmation();
            }}
          />
        </FieldGroup>
        <Button
          size="sm"
          className="w-full"
          disabled={busy || !eligible || (scope === 'document' && !confirmed)}
          onClick={() => void apply()}
        >
          {busy ? 'Converting…' : 'Convert'}
        </Button>
      </div>
      <Field className="gap-1.5">
        <FieldLabel htmlFor="conversion-preview">Conversion preview</FieldLabel>
        <Textarea
          id="conversion-preview"
          className="resize-y"
          value={plan?.text ?? ''}
          placeholder="No active preview"
          aria-describedby="preview-status"
          rows={2}
          readOnly
        />
        <p
          id="preview-status"
          role="status"
          className="min-h-4 text-xs text-muted-foreground"
        >
          {previewStatus}
        </p>
      </Field>
      <Field orientation="horizontal">
        <Switch
          size="sm"
          id="preserve-formatting"
          checked={preserveFormatting}
          disabled={busy}
          onCheckedChange={(value) => {
            setPreserve(value);
            resetConfirmation();
          }}
        />
        <FieldLabel htmlFor="preserve-formatting">
          Preserve formatting
        </FieldLabel>
      </Field>
      <ConverterSelect
        id="target-font"
        label="Target font"
        value={selectedFont}
        items={fontItems}
        disabled={busy}
        onChange={(value) => {
          setFontChoice(value);
          resetConfirmation();
        }}
      />
      {selectedFont === customFont && (
        <Field className="gap-1">
          <FieldLabel htmlFor="custom-font">Font family</FieldLabel>
          <Input
            id="custom-font"
            value={customFamily}
            maxLength={100}
            disabled={busy}
            aria-describedby="target-font-hint"
            onChange={(event) => {
              setCustomFamily(event.currentTarget.value);
              resetConfirmation();
            }}
          />
          <FieldDescription id="target-font-hint">
            Use a compatible font available to Word.
          </FieldDescription>
        </Field>
      )}
      {!font.trim() && (
        <p className="text-sm text-warning">Enter a target font to convert.</p>
      )}
      {previewScope === 'selection' &&
        source !== autoDetect &&
        source !== 'Unicode' && (
          <Field orientation="horizontal">
            <Switch
              size="sm"
              id="override-source"
              checked={override}
              disabled={busy || loading}
              aria-describedby="override-hint"
              onCheckedChange={(value) => {
                setOverride(value);
                resetConfirmation();
              }}
            />
            <div>
              <FieldLabel htmlFor="override-source">
                Override source font detection
              </FieldLabel>
              <FieldDescription id="override-hint">
                Use on selected legacy Tamil only. Words typed in Latin can
                share the same character codes.
              </FieldDescription>
            </div>
          </Field>
        )}
      {previewScope === 'document' && (
        <Field orientation="horizontal">
          <Checkbox
            id="confirm-document"
            checked={confirmed}
            disabled={busy || !eligible}
            onCheckedChange={setConfirmed}
          />
          <FieldLabel htmlFor="confirm-document">
            Confirm conversion of the entire document body
          </FieldLabel>
        </Field>
      )}
      <div aria-busy={loading} className="[overflow-anchor:none]">
        {reading?.analysis ? (
          <Distribution
            analysis={reading.analysis}
            eligible={plan?.converted ?? 0}
            current={!loading && !busy && !previewUsed && !error}
          />
        ) : (
          loading && (
            <div
              aria-hidden="true"
              className="flex flex-col gap-2 border-y py-2"
            >
              <Skeleton className="h-4 w-28" />
              <Skeleton className="h-2 w-full rounded-full" />
              <Skeleton className="h-3 w-4/5" />
              <Skeleton className="h-3 w-3/5" />
              <Skeleton className="h-4 w-24" />
            </div>
          )
        )}
        {reading?.analysis?.blocked && (
          <Alert variant="warning">
            <AlertDescription>{reading.analysis.blocked}</AlertDescription>
          </Alert>
        )}
        {reading && !reading.analysis?.total && (
          <p className="text-sm text-muted-foreground">
            Choose a range that contains text.
          </p>
        )}
      </div>
      {error && (
        <Alert variant="destructive" role="alert">
          <AlertDescription>{error}</AlertDescription>
        </Alert>
      )}
      {summary && (
        <section
          aria-labelledby="result-heading"
          role="status"
          className="border-t pt-3"
        >
          <h2 id="result-heading" className="mb-2 text-sm font-semibold">
            Conversion result
          </h2>
          <dl className="grid grid-cols-2 gap-2 text-xs">
            {(['converted', 'unchanged', 'skipped', 'failed'] as const).map(
              (key) => (
                <div key={key}>
                  <dt className="text-muted-foreground capitalize">{key}</dt>
                  <dd className="text-sm font-medium tabular-nums">
                    {number.format(summary[key])} characters
                  </dd>
                </div>
              )
            )}
          </dl>
        </section>
      )}
    </FieldGroup>
  );
}
