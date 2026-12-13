import { useState } from 'react';

import { Alert, AlertDescription } from '@/components/ui/alert';
import { Button } from '@/components/ui/button';
import { Field, FieldGroup, FieldLabel } from '@/components/ui/field';
import {
  Select,
  SelectContent,
  SelectGroup,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from '@/components/ui/select';
import { Textarea } from '@/components/ui/textarea';
import { convert, encodings } from '@/features/font-converter/encoding';

const encodingItems = encodings.map((value) => ({ value, label: value }));

export function ConverterSelect({
  id,
  label,
  value,
  items = encodingItems,
  disabled,
  onChange,
}: {
  id: string;
  label: string;
  value: string;
  items?: readonly { label: string; value: string }[];
  disabled?: boolean;
  onChange: (value: string) => void;
}) {
  return (
    <Field className="min-w-0 gap-1.5">
      <FieldLabel htmlFor={id}>{label}</FieldLabel>
      <Select
        items={items}
        disabled={disabled}
        value={value}
        onValueChange={(next) => {
          if (next !== null) onChange(next);
        }}
      >
        <SelectTrigger id={id} className="w-full">
          <SelectValue className="min-w-0 truncate" />
        </SelectTrigger>
        <SelectContent align="start" alignItemWithTrigger={false}>
          <SelectGroup>
            {items.map(({ value, label }) => (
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

export function PasteConverter() {
  const [source, setSource] = useState('Bamini');
  const [target, setTarget] = useState('Unicode');
  const [text, setText] = useState('');
  const [message, setMessage] = useState('');
  const conversion = convert(text, source, target);

  return (
    <FieldGroup className="gap-3">
      <FieldGroup className="grid grid-cols-2 gap-2">
        <ConverterSelect
          id="source-encoding"
          label="Source encoding"
          value={source}
          onChange={setSource}
        />
        <ConverterSelect
          id="target-encoding"
          label="Target encoding"
          value={target}
          onChange={setTarget}
        />
      </FieldGroup>
      <div>
        <Button
          size="sm"
          variant="outline"
          onClick={() => {
            setSource(target);
            setTarget(source);
          }}
        >
          Swap
        </Button>
      </div>
      <Field className="gap-1.5">
        <FieldLabel htmlFor="source-text">Source text</FieldLabel>
        <Textarea
          id="source-text"
          className="resize-y"
          value={text}
          onChange={(event) => {
            setText(event.currentTarget.value);
            setMessage('');
          }}
          rows={4}
          spellCheck={false}
        />
      </Field>
      <Field className="gap-1.5">
        <FieldLabel htmlFor="conversion-preview">Conversion preview</FieldLabel>
        <Textarea
          id="conversion-preview"
          className="resize-y"
          value={conversion.text}
          rows={4}
          readOnly
        />
      </Field>
      {conversion.warnings.map((warning) => (
        <Alert variant="warning" key={warning}>
          <AlertDescription>{warning}</AlertDescription>
        </Alert>
      ))}
      <div>
        <Button
          disabled={!text}
          onClick={() => {
            void navigator.clipboard.writeText(conversion.text).then(
              () => setMessage('Copied preview.'),
              () => setMessage('The preview could not be copied.')
            );
          }}
        >
          Copy preview
        </Button>
      </div>
      {message && <p role="status">{message}</p>}
    </FieldGroup>
  );
}
