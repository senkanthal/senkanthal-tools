import { compose } from '@senkanthal/transliteration';
import { type KeyboardEvent, useEffect, useRef, useState } from 'react';

import { Alert, AlertDescription } from '@/components/ui/alert';
import { Button } from '@/components/ui/button';
import {
  Field,
  FieldDescription,
  FieldGroup,
  FieldLabel,
} from '@/components/ui/field';
import { Switch } from '@/components/ui/switch';
import { Skeleton } from '@/components/ui/skeleton';
import { Textarea } from '@/components/ui/textarea';
import type { OfficeHost } from '@/office/office-host';
import { type CandidateWord, useModel } from '@/features/tamil-input/use-model';

export function TamilInput({ host }: { host: OfficeHost | null }) {
  const [text, setText] = useState('');
  const [completedText, setCompletedText] = useState('');
  const [showCandidateSkeleton, setShowCandidateSkeleton] = useState(false);
  const [tamil, setTamil] = useState(true);
  const [caret, setCaret] = useState(0);
  const [choices, setChoices] = useState(new Map<number, string>());
  const [highlight, setHighlight] = useState(0);
  const [retry, setRetry] = useState(0);
  const [snapshot, setSnapshot] =
    useState<Awaited<ReturnType<OfficeHost['read']>>>();
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');
  const [error, setError] = useState(false);
  const textarea = useRef<HTMLTextAreaElement>(null);
  const model = useModel(text, tamil, retry);
  const active = model.words.find(
    (word) => caret > word.offset && caret <= word.offset + word.word.length
  );
  const result = tamil ? compose(text, model.words, choices) : text;

  useEffect(() => {
    if (!model.waiting) {
      setCompletedText(result);
      setShowCandidateSkeleton(false);
      return;
    }
    const timer = setTimeout(() => setShowCandidateSkeleton(true), 180);
    return () => clearTimeout(timer);
  }, [model.waiting, result]);

  function choose(word: CandidateWord, value: string) {
    const next = new Map(choices);
    next.set(word.offset, value);
    setChoices(next);
    textarea.current?.focus();
  }

  function edit(value: string, position: number) {
    // Preserve decisions for words outside the edited span, including offsets after it.
    let prefix = 0;
    while (
      prefix < Math.min(text.length, value.length) &&
      text[prefix] === value[prefix]
    )
      prefix++;
    let suffix = 0;
    while (
      suffix < Math.min(text.length, value.length) - prefix &&
      text[text.length - 1 - suffix] === value[value.length - 1 - suffix]
    )
      suffix++;
    const kept = new Map<number, string>();
    for (const match of text.matchAll(/[A-Za-z]+/g)) {
      const selected = choices.get(match.index);
      if (!selected) continue;
      const end = match.index + match[0].length;
      const offset =
        end <= prefix
          ? match.index
          : match.index >= text.length - suffix
            ? match.index + value.length - text.length
            : -1;
      if (
        offset < 0 ||
        /[A-Za-z]/.test(value[offset - 1] ?? '') ||
        /[A-Za-z]/.test(value[offset + match[0].length] ?? '') ||
        value.slice(offset, offset + match[0].length) !== match[0]
      )
        continue;
      kept.set(offset, selected);
    }
    setChoices(kept);
    setText(value);
    setCaret(position);
    setSnapshot(undefined);
    setHighlight(0);
    setMessage('');
  }

  async function perform(action: () => Promise<string>) {
    setBusy(true);
    setError(false);
    setMessage('');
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

  function insert() {
    if (!host || !result || model.waiting || model.failed || busy) return;
    void perform(async () => {
      if (snapshot) {
        const { planDocument } = await import('@/office/document-plan');
        const words = new Map(
          model.words.map((word) => [word.word, word.candidates])
        );
        let offset = 0;
        const plan = planDocument(snapshot.xml, 'selection', (paragraph) => {
          const value = paragraph.replace(
            /[A-Za-z]+/g,
            (word, position: number) =>
              choices.get(offset + position) ?? words.get(word)?.[0] ?? word
          );
          offset += paragraph.length + 1;
          return { text: tamil ? value : paragraph, warnings: [] };
        });
        if (!plan.changed) return 'The selection already matches the preview.';
        await host.replace('selection', snapshot, plan.xml);
        setSnapshot(undefined);
        return 'Converted the Word selection.';
      }
      await host.insert(result);
      return 'Inserted text in Word.';
    });
  }

  function handleKeys(event: KeyboardEvent<HTMLTextAreaElement>) {
    if (event.nativeEvent.isComposing) return;
    if ((event.ctrlKey || event.metaKey) && event.key === 'Enter' && host) {
      event.preventDefault();
      insert();
      return;
    }
    if (!event.altKey || !active?.candidates.length) return;
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      const count = active.candidates.length;
      setHighlight(
        (index) =>
          (index + count + (event.key === 'ArrowDown' ? 1 : -1)) % count
      );
    }
    if (event.key === 'Enter') {
      event.preventDefault();
      choose(active, active.candidates[highlight % active.candidates.length]);
    }
  }

  return (
    <FieldGroup className="gap-3">
      <Field orientation="horizontal">
        <Switch id="tamil-mode" checked={tamil} onCheckedChange={setTamil} />
        <FieldLabel htmlFor="tamil-mode">
          {tamil ? 'Tamil input' : 'English input'}
        </FieldLabel>
      </Field>
      <Field className="gap-1.5">
        <FieldLabel htmlFor="tanglish-text">
          {tamil ? 'Tanglish text' : 'English text'}
        </FieldLabel>
        <Textarea
          id="tanglish-text"
          aria-describedby="tanglish-hint"
          ref={textarea}
          className="resize-y"
          rows={5}
          value={text}
          spellCheck={false}
          onChange={(event) =>
            edit(event.currentTarget.value, event.currentTarget.selectionStart)
          }
          onSelect={(event) => {
            setCaret(event.currentTarget.selectionStart);
            setHighlight(0);
          }}
          onKeyDown={handleKeys}
        />
        <FieldDescription id="tanglish-hint">
          {tamil
            ? 'Alt+↑/↓ to move through candidates. Alt+Enter to choose.'
            : 'Text passes through as entered.'}
        </FieldDescription>
      </Field>
      {model.failed && (
        <Alert variant="destructive">
          <AlertDescription>
            The Tamil model could not load or run in this browser.{' '}
            <Button
              variant="outline"
              size="sm"
              onClick={() => setRetry(retry + 1)}
            >
              Retry
            </Button>
          </AlertDescription>
        </Alert>
      )}
      <div className="min-h-7">
        {model.waiting && showCandidateSkeleton ? (
          <div role="status" className="flex gap-1.5">
            <span className="sr-only">Preparing Tamil suggestions…</span>
            <Skeleton className="h-7 w-16" />
            <Skeleton className="h-7 w-12" />
            <Skeleton className="h-7 w-14" />
          </div>
        ) : (
          active && (
            <section
              aria-label="Tamil candidates"
              className="flex flex-wrap items-center gap-1.5"
            >
              {active.candidates.map((candidate, index) => (
                <Button
                  key={candidate}
                  size="sm"
                  variant={index === highlight ? 'default' : 'outline'}
                  aria-pressed={
                    (choices.get(active.offset) ?? active.candidates[0]) ===
                    candidate
                  }
                  onClick={() => choose(active, candidate)}
                >
                  <span lang={candidate === active.word ? 'en' : 'ta'}>
                    {candidate}
                  </span>
                </Button>
              ))}
              <span className="sr-only" role="status">
                {active.candidates[highlight % active.candidates.length]}
              </span>
            </section>
          )
        )}
      </div>
      <Field className="gap-1.5">
        <FieldLabel htmlFor="composed-text">Composed text</FieldLabel>
        <Textarea
          id="composed-text"
          className="resize-y"
          value={model.waiting && text ? completedText : result}
          aria-busy={model.waiting}
          rows={4}
          readOnly
        />
      </Field>
      <div className="flex flex-wrap items-center gap-1.5">
        {host && (
          <Button
            disabled={busy || !text || model.waiting || model.failed}
            onClick={insert}
          >
            {snapshot ? 'Convert selection' : 'Insert in Word'}
          </Button>
        )}
        {host && (
          <Button
            variant="outline"
            disabled={busy}
            onClick={() =>
              void perform(async () => {
                const value = await host.read('selection');
                if (!value.text.trim())
                  throw new Error('Select text in Word first.');
                const { planDocument } = await import('@/office/document-plan');
                const normalized = planDocument(
                  value.xml,
                  'selection',
                  (paragraph) => ({ text: paragraph, warnings: [] })
                ).text;
                setText(normalized);
                setChoices(new Map());
                setSnapshot(value);
                setCaret(normalized.length);
                setHighlight(0);
                setTamil(true);
                return 'Loaded the Word selection.';
              })
            }
          >
            Load selection
          </Button>
        )}
        <Button
          variant={host ? 'outline' : 'default'}
          disabled={!text || busy || model.waiting || model.failed}
          onClick={() =>
            void perform(async () => {
              await navigator.clipboard.writeText(result);
              return 'Copied composed text.';
            })
          }
        >
          Copy text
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
