export type Scope = 'selection' | 'document';

type Snapshot = { id: number; text: string; xml: string };

export interface OfficeHost {
  onSelectionChange(handler: () => void): () => void;
  read(scope: Scope, allowEmpty?: boolean): Promise<Snapshot>;
  replace(scope: Scope, expected: Snapshot, xml: string): Promise<void>;
  insert(text: string): Promise<void>;
}

export async function getOfficeHost() {
  if (typeof Office === 'undefined') return null;
  const ready = await Promise.race([
    Office.onReady(),
    new Promise<null>((resolve) => setTimeout(() => resolve(null), 6000)),
  ]);
  if (ready?.host !== Office.HostType.Word) return null;
  if (
    typeof Word === 'undefined' ||
    !Office.context.requirements.isSetSupported('WordApi', '1.3')
  )
    return 'unsupported' as const;
  const { wordHost } = await import('@/office/word-host');
  return wordHost;
}
