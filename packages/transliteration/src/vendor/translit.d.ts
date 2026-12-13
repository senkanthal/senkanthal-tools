export class Transliterator {
  static load(options: {
    model: ArrayBuffer;
    json: ArrayBuffer;
    words: ArrayBuffer;
    rerank: unknown;
    simd?: boolean;
  }): Promise<Transliterator>;

  readonly simd: boolean;
  word(input: string): { candidates: { text: string }[] };
}
