import { useMemo, useState } from 'react';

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
  Select,
  SelectContent,
  SelectGroup,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from '@/components/ui/select';
import { Textarea } from '@/components/ui/textarea';
import { planDocument } from '@/office/document-plan';
import {
  convert,
  encodings,
  identifyEncoding,
} from '@/features/font-converter/encoding';
import type { OfficeHost, Scope } from '@/office/office-host';

type Snapshot = Awaited<ReturnType<OfficeHost['read']>> & { scope: Scope };

const encodingItems = encodings.map((value) => ({ value, label: value }));

function EncodingField({
  id,
  label,
  value,
  onChange,
}: {
  id: string;
  label: string;
  value: string;
  onChange: (value: string) => void;
}) {
  return (
    <Field className="min-w-0 gap-1.5">
      <FieldLabel htmlFor={id}>{label}</FieldLabel>
      <Select
        items={encodingItems}
        value={value}
        onValueChange={(next) => {
          if (next !== null) onChange(next);
        }}
      >
        <SelectTrigger id={id} className="w-full">
          <SelectValue />
        </SelectTrigger>
        <SelectContent align="start" alignItemWithTrigger={false}>
          <SelectGroup>
            {encodingItems.map(({ value, label }) => (
              <SelectItem key={value} value={value}>
                {label}
              </SelectItem>
            ))}
          </SelectGroup>
        </SelectContent>
      </Select>
    </Field>
  );
}

export function FontConverter({ host }: { host: OfficeHost | null }) {
  const [source, setSource] = useState('Bamini');
  const [target, setTarget] = useState('Unicode');
  const [text, setText] = useState('');
  const [font, setFont] = useState('');
  const [snapshot, setSnapshot] = useState<Snapshot>();
  const [confirmed, setConfirmed] = useState(false);
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');
  const [error, setError] = useState(false);
  const conversion = useMemo(
    () => convert(text, source, target),
    [text, source, target]
  );
  const { plan, planError } = useMemo(() => {
    if (!snapshot) return {};
    try {
      return {
        plan: planDocument(
          snapshot.xml,
          snapshot.scope,
          (value) => convert(value, source, target),
          font
        ),
      };
    } catch (cause) {
      return {
        planError:
          cause instanceof Error
            ? cause.message
            : 'Word could not prepare this range.',
      };
    }
  }, [snapshot, source, target, font]);

  async function run(action: () => Promise<string>) {
    setBusy(true);
    setMessage('');
    setError(false);
    try {
      setMessage(await action());
    } catch (cause) {
      setMessage(
        cause instanceof Error
          ? cause.message
          : 'Word could not finish the operation.'
      );
      setError(true);
    } finally {
      setBusy(false);
    }
  }

  function load(scope: Scope) {
    if (!host) return;
    setSnapshot(undefined);
    setConfirmed(false);
    void run(async () => {
      const value = await host.read(scope);
      if (!value.text.trim())
        throw new Error('Select some text in Word first.');
      setText(value.text);
      setSnapshot({ ...value, scope });
      return scope === 'document'
        ? 'Loaded the main document body.'
        : 'Loaded the Word selection.';
    });
  }

  return (
    <FieldGroup className="gap-3">
      <FieldGroup className="grid grid-cols-2 gap-2">
        <EncodingField
          id="source-encoding"
          label="Source encoding"
          value={source}
          onChange={(value) => {
            setSource(value);
            setConfirmed(false);
          }}
        />
        <EncodingField
          id="target-encoding"
          label="Target encoding"
          value={target}
          onChange={(value) => {
            setTarget(value);
            setConfirmed(false);
          }}
        />
      </FieldGroup>
      <div className="flex flex-wrap items-center gap-1.5">
        <Button
          size="sm"
          variant="outline"
          onClick={() => {
            setSource(target);
            setTarget(source);
            setConfirmed(false);
          }}
        >
          Swap
        </Button>
        <Button
          size="sm"
          variant="outline"
          disabled={!text}
          onClick={() => {
            const detected = identifyEncoding(text);
            setError(false);
            setConfirmed(false);
            if (detected) setSource(detected);
            setMessage(
              detected
                ? 'Detected Unicode Tamil.'
                : 'Choose the source encoding. Legacy Tamil and English can use the same characters.'
            );
          }}
        >
          Detect source
        </Button>
      </div>
      {host && (
        <div className="flex flex-wrap items-center gap-1.5">
          <Button
            variant="outline"
            disabled={busy}
            onClick={() => load('selection')}
          >
            Load selection
          </Button>
          <Button
            variant="outline"
            disabled={busy}
            onClick={() => load('document')}
          >
            Load document
          </Button>
        </div>
      )}
      <Field className="gap-1.5">
        <FieldLabel htmlFor="source-text">Source text</FieldLabel>
        <Textarea
          id="source-text"
          className="resize-y"
          value={text}
          onChange={(event) => {
            setText(event.currentTarget.value);
            setSnapshot(undefined);
            setConfirmed(false);
            setMessage('');
          }}
          rows={4}
          spellCheck={false}
        />
      </Field>
      {snapshot && (
        <Field className="gap-1.5">
          <FieldLabel htmlFor="target-font">Target font family</FieldLabel>
          <Input
            id="target-font"
            aria-describedby="target-font-hint"
            value={font}
            maxLength={100}
            onChange={(event) => {
              setFont(event.currentTarget.value);
              setConfirmed(false);
            }}
          />
          <FieldDescription id="target-font-hint">
            Optional. Applies to text in changed runs. Use a font installed in
            Word.
          </FieldDescription>
        </Field>
      )}
      <Field className="gap-1.5">
        <FieldLabel htmlFor="conversion-preview">Conversion preview</FieldLabel>
        <Textarea
          id="conversion-preview"
          className="resize-y"
          value={plan?.text ?? conversion.text}
          rows={4}
          readOnly
        />
      </Field>
      {(plan?.warnings ?? conversion.warnings).map((warning) => (
        <Alert variant="warning" key={warning}>
          <AlertDescription>{warning}</AlertDescription>
        </Alert>
      ))}
      {planError && (
        <Alert variant="warning">
          <AlertDescription>
            {planError} You can still copy the text preview.
          </AlertDescription>
        </Alert>
      )}
      {plan && (
        <p className="text-xs text-muted-foreground">
          {plan.changed} paragraphs will change. {plan.unchanged} unchanged.
        </p>
      )}
      {snapshot?.scope === 'document' && Boolean(plan?.changed) && (
        <Field orientation="horizontal">
          <Checkbox
            id="confirm-document"
            checked={confirmed}
            onCheckedChange={setConfirmed}
          />
          <FieldLabel htmlFor="confirm-document">
            Apply the preview to the main document body
          </FieldLabel>
        </Field>
      )}
      <div className="flex flex-wrap items-center gap-1.5">
        {snapshot && (
          <Button
            disabled={
              busy ||
              !plan?.changed ||
              (snapshot.scope === 'document' && !confirmed)
            }
            onClick={() => {
              if (!plan || !host) return;
              void run(async () => {
                await host.replace(snapshot.scope, snapshot, plan.xml);
                setSnapshot(undefined);
                setConfirmed(false);
                return 'Converted text in Word.';
              });
            }}
          >
            {snapshot.scope === 'document'
              ? 'Convert document'
              : 'Convert selection'}
          </Button>
        )}
        <Button
          variant={snapshot ? 'outline' : 'default'}
          disabled={!text || busy}
          onClick={() =>
            void run(async () => {
              await navigator.clipboard.writeText(
                plan?.text ?? conversion.text
              );
              return 'Copied preview.';
            })
          }
        >
          Copy preview
        </Button>
      </div>
      {message && (
        <Alert
          variant={error ? 'destructive' : 'default'}
          role={error ? 'alert' : 'status'}
        >
          <AlertDescription>{message}</AlertDescription>
        </Alert>
      )}
    </FieldGroup>
  );
}
