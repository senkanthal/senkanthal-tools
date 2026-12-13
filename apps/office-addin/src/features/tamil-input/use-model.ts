import { romanWords } from '@senkanthal/transliteration';
import { useEffect, useMemo, useRef, useState } from 'react';

export type CandidateWord = {
  word: string;
  offset: number;
  candidates: string[];
};
type Result = { request: object; words: CandidateWord[]; error?: boolean };

export function useModel(value: string, enabled: boolean, retry: number) {
  const worker = useRef<Worker | null>(null);
  const sequence = useRef(0);
  const [result, setResult] = useState<Result>();
  const request = useMemo(
    () => ({ words: enabled ? romanWords(value) : [], retry }),
    [value, enabled, retry]
  );

  useEffect(() => () => worker.current?.terminate(), []);

  useEffect(() => {
    const id = ++sequence.current;
    if (!request.words.length) return;
    const timer = setTimeout(() => {
      try {
        worker.current ??= new Worker(
          new URL('@/features/tamil-input/model.worker.ts', import.meta.url),
          { type: 'module' }
        );
        worker.current.onmessage = ({
          data,
        }: MessageEvent<{
          id: number;
          results?: string[][];
          error?: boolean;
        }>) => {
          if (data.id !== id || sequence.current !== id) return;
          const results = data.results;
          setResult({
            request,
            words: results
              ? request.words.map((word, index) => ({
                  ...word,
                  candidates: results[index],
                }))
              : [],
            error: data.error,
          });
        };
        worker.current.onerror = () => {
          if (sequence.current !== id) return;
          worker.current?.terminate();
          worker.current = null;
          setResult({ request, words: [], error: true });
        };
        worker.current.postMessage({
          id,
          words: request.words.map(({ word }) => word),
        });
      } catch {
        setResult({ request, words: [], error: true });
      }
    }, 45);
    return () => {
      clearTimeout(timer);
      sequence.current++;
    };
  }, [request]);

  return {
    words: result?.request === request ? result.words : [],
    waiting: !!request.words.length && result?.request !== request,
    failed: result?.request === request && result.error,
  };
}
