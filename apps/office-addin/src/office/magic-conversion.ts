import { XMLSerializer, type Element } from '@xmldom/xmldom';

import {
  analyzeRuns,
  autoDetect,
  replacement,
  type Evidence,
  type TextRun,
} from '@/features/font-converter/detection';
import { convert } from '@/features/font-converter/encoding';
import {
  child,
  childElements,
  containsOnly,
  documentBody,
  parseRange,
  setRunFont,
  word,
  writableBody,
  xmlSpace,
} from '@/office/document-plan';
import type { Scope } from '@/office/office-host';

const serializer = new XMLSerializer();
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';

function attribute(element: Element | undefined, name = 'val') {
  return element?.getAttributeNS(word, name) || undefined;
}

function fontResolver(document: ReturnType<typeof parseRange>) {
  const styles = Array.from(document.getElementsByTagNameNS(word, 'style'));
  const byId = new Map(
    styles.map((style) => [attribute(style, 'styleId'), style])
  );
  const defaults = (type: string) =>
    styles.find(
      (style) =>
        attribute(style, 'type') === type &&
        ['1', 'true', 'on'].includes(attribute(style, 'default') ?? '')
    );
  const base = document.getElementsByTagNameNS(word, 'rPrDefault').item(0);
  const root = base ? child(base, 'rPr') : undefined;
  const theme = document.getElementsByTagNameNS(drawing, 'fontScheme').item(0);

  function themeFont(name: string, tamil: boolean) {
    const match = /^(major|minor)(Ascii|HAnsi|Bidi|EastAsia)$/i.exec(name);
    if (!theme || !match) return '';
    const table = Array.from(
      theme.getElementsByTagNameNS(drawing, match[1].toLowerCase() + 'Font')
    )[0];
    if (!table) return '';
    if (tamil) {
      const script = Array.from(
        table.getElementsByTagNameNS(drawing, 'font')
      ).find((entry) => entry.getAttribute('script') === 'Taml');
      if (script) return script.getAttribute('typeface') ?? '';
    }
    const slot = /bidi/i.test(match[2])
      ? 'cs'
      : /eastasia/i.test(match[2])
        ? 'ea'
        : 'latin';
    return (
      table
        .getElementsByTagNameNS(drawing, slot)
        .item(0)
        ?.getAttribute('typeface') ?? ''
    );
  }

  function ancestry(
    style: Element | undefined,
    seen = new Set<Element>()
  ): Element[] {
    if (!style || seen.has(style)) return [];
    seen.add(style);
    return [
      ...ancestry(byId.get(attribute(child(style, 'basedOn'))), seen),
      style,
    ];
  }

  return (run: Element, paragraph: Element) => {
    const runProps = child(run, 'rPr');
    const paragraphStyle = byId.get(
      attribute(child(child(paragraph, 'pPr'), 'pStyle'))
    );
    const characterStyle = byId.get(attribute(child(runProps, 'rStyle')));
    const properties = [
      root,
      ...ancestry(paragraphStyle ?? defaults('paragraph')).map((style) =>
        child(style, 'rPr')
      ),
      ...ancestry(characterStyle ?? defaults('character')).map((style) =>
        child(style, 'rPr')
      ),
      runProps,
    ];
    function resolve(slots: string[], tamil: boolean) {
      for (const slot of slots) {
        for (const props of properties.toReversed()) {
          const fonts = child(props, 'rFonts');
          const reference =
            attribute(fonts, slot === 'cs' ? 'cstheme' : slot + 'Theme') ??
            (slot === 'cs' ? attribute(fonts, 'csTheme') : undefined);
          if (reference) return themeFont(reference, tamil);
          const family = attribute(fonts, slot);
          if (family) return family;
        }
      }
      return '';
    }
    const font = resolve(['hAnsi', 'ascii'], false);
    return {
      font,
      asciiFont: resolve(['ascii', 'hAnsi'], false),
      tamilFont: resolve(['cs', 'hAnsi', 'ascii'], true),
    };
  };
}

type AnalyzedRun = TextRun & {
  run: Element;
  node: Element;
  start: number;
  end: number;
};
type Segment = ReturnType<typeof analyzeRuns> & {
  runs: AnalyzedRun[];
  prefix: string;
};
type Distribution = { label: string; evidence: Evidence; count: number };
const characters = (value: string) => [...value].length;

export function analyzeDocument(xml: string, scope: Scope) {
  const document = parseRange(xml);
  const body = documentBody(document);
  if (!body) throw new Error('Word returned no main document body.');
  let blocked = '';
  try {
    writableBody(document, scope);
    if (
      Array.from(document.getElementsByTagNameNS(word, 'trackRevisions')).some(
        (element) => !['0', 'false', 'off'].includes(attribute(element) ?? '')
      )
    )
      throw new Error('Turn off Track Changes before converting.');
    for (const paragraph of childElements(body).filter(
      (item) => item.localName === 'p'
    )) {
      if (
        !containsOnly(paragraph, ['pPr', 'r']) ||
        paragraph.getElementsByTagNameNS(word, 'sectPr').length ||
        childElements(paragraph).some(
          (item) =>
            item.localName === 'r' &&
            (!containsOnly(item, ['rPr', 't', 'tab', 'br', 'cr']) ||
              item.getElementsByTagNameNS(word, 'rPrChange').length)
        ) ||
        paragraph.getElementsByTagNameNS(word, 'pPrChange').length
      ) {
        throw new Error(
          'This range contains links, fields, revisions, or other unsupported content. Select plain paragraphs.'
        );
      }
    }
  } catch (cause) {
    blocked = (cause as Error).message;
  }

  const segments: Segment[] = [];
  const fonts = new Map<string, number>();
  const distribution = new Map<string, Distribution>();
  const cache = new Map<string, boolean>();
  const resolveFont = fontResolver(document);
  let separator = '';
  let firstParagraph = true;
  for (const paragraph of Array.from(body.getElementsByTagNameNS(word, 'p'))) {
    if (!firstParagraph) separator += '\n';
    firstParagraph = false;
    let runs: AnalyzedRun[] = [];
    let position = 0;
    function finish() {
      if (runs.length === 0) return;
      const analyzed = analyzeRuns(runs, cache);
      for (const { label, evidence, start, end } of analyzed.ranges) {
        const row = distribution.get(label) ?? { label, evidence, count: 0 };
        row.count += characters(analyzed.text.slice(start, end));
        distribution.set(label, row);
      }
      segments.push({ ...analyzed, runs, prefix: separator });
      separator = '';
      runs = [];
      position = 0;
    }
    function extract(container: Element) {
      for (const entry of childElements(container)) {
        if (entry.namespaceURI !== word || entry.localName === 'pPr') continue;
        if (entry.localName !== 'r') {
          finish();
          if (entry.localName !== 'p') extract(entry);
          finish();
          continue;
        }
        const families = resolveFont(entry, paragraph);
        for (const node of childElements(entry)) {
          if (node.localName === 'rPr') continue;
          if (node.namespaceURI !== word || node.localName !== 't') {
            finish();
            if (node.localName === 'tab') separator += '\t';
            if (node.localName === 'br' || node.localName === 'cr')
              separator += '\n';
            continue;
          }
          const text = node.textContent ?? '';
          for (const match of text.matchAll(
            /[\u0b80-\u0bff]+|[ -~]+|[^ -~\u0b80-\u0bff]+/gu
          )) {
            const value = match[0];
            const font = /^[ -~]/u.test(value)
              ? families.asciiFont
              : families.font;
            const effective = /^[\u0b80-\u0bff]/u.test(value)
              ? families.tamilFont
              : font;
            if (effective)
              fonts.set(
                effective,
                (fonts.get(effective) ?? 0) + characters(value)
              );
            runs.push({
              font,
              tamilFont: families.tamilFont,
              run: entry,
              node,
              text: value,
              start: position,
              end: position + value.length,
            });
            position += value.length;
          }
        }
      }
    }
    extract(paragraph);
    finish();
  }
  const rows = [...distribution.values()].sort((a, b) => b.count - a.count);
  return {
    xml,
    blocked,
    segments,
    trailingSeparator: separator,
    distribution: rows,
    fonts: [...fonts].sort((a, b) => b[1] - a[1]),
    total: rows.reduce((sum, row) => sum + row.count, 0),
  };
}

type Options = {
  source: string;
  target: string;
  font: string;
  preserveFormatting: boolean;
  override: boolean;
};
type Piece = { value: string; converted: boolean; node: Element };

export function planMagicConversion(
  analysis: ReturnType<typeof analyzeDocument>,
  options: Options
) {
  const { source, target, font, preserveFormatting, override } = options;
  const document = parseRange(analysis.xml);
  const body = documentBody(document)!;
  const originalRuns = Array.from(body.getElementsByTagNameNS(word, 'r'));
  // Analysis keeps coordinates on the source tree. Build the edited tree by
  // run index so changing options never mutates the snapshot or its analysis.
  const analysisBody = analysis.segments[0]?.runs[0]?.run.ownerDocument;
  const before = analysisBody && documentBody(analysisBody);
  const indices = new Map(
    Array.from(before?.getElementsByTagNameNS(word, 'r') ?? [], (run, i) => [
      run,
      i,
    ])
  );
  const updates = new Map<Element, Piece[]>();
  const changedRuns = new Set<Element>();
  const results = { converted: 0, unchanged: 0, skipped: 0, failed: 0 };
  const preview: string[] = [];
  const replacements = new Map<string, ReturnType<typeof replacement>>();

  for (const segment of analysis.segments) {
    const output: string[] = [];
    let runIndex = 0;
    function append(
      start: number,
      end: number,
      converted?: string,
      encoding?: string
    ) {
      while (segment.runs[runIndex].end <= start) runIndex++;
      const parts: { run: AnalyzedRun; input: string }[] = [];
      for (let i = runIndex; i < segment.runs.length; i++) {
        const run = segment.runs[i];
        parts.push({
          run,
          input: segment.text.slice(
            Math.max(start, run.start),
            Math.min(end, run.end)
          ),
        });
        if (run.end >= end) break;
      }
      let values = parts.map(({ input }) => input);
      if (converted !== undefined && encoding) {
        // Preserve the source run of each separable sequence. A sequence
        // that crosses a format boundary inherits its first glyph's style.
        values = Array.from({ length: parts.length }, () => '');
        const original = segment.text.slice(start, end);
        if (parts.length === 1 || original.length > 128) {
          values[0] = converted;
        } else {
          let first = 0;
          let partIndex = 0;
          let partEnd = parts[0].input.length;
          let remaining = converted;
          let boundary = 0;
          for (const glyph of original) {
            boundary += glyph.length;
            if (boundary === original.length) break;
            const left = convert(
              original.slice(first, boundary),
              encoding,
              target
            ).text;
            const right = convert(
              original.slice(boundary),
              encoding,
              target
            ).text;
            if (left + right !== remaining) continue;
            values[partIndex] += left;
            remaining = right;
            first = boundary;
            while (partEnd <= first) {
              partIndex++;
              partEnd += parts[partIndex].input.length;
            }
          }
          values[partIndex] += remaining;
        }
      }
      for (const [index, { run }] of parts.entries()) {
        const pieces = updates.get(run.run) ?? [];
        const value = values[index];
        const last = pieces.at(-1);
        const changing = converted !== undefined;
        if (changing) changedRuns.add(run.run);
        if (last?.node === run.node && last.converted === changing)
          last.value += value;
        else pieces.push({ value, converted: changing, node: run.node });
        updates.set(run.run, pieces);
        output.push(value);
      }
    }

    for (const range of segment.ranges) {
      const input = segment.text.slice(range.start, range.end);
      const size = characters(input);
      const key = [range.encoding ?? range.label, input].join('\0');
      if (!replacements.has(key)) {
        if (replacements.size >= 4096) replacements.clear();
        replacements.set(
          key,
          replacement(range, input, source, target, override)
        );
      }
      const result = replacements.get(key);
      const boundaryNeedsReview =
        result &&
        preserveFormatting &&
        input.length > 128 &&
        segment.runs.some(
          (run) => range.start < run.end && run.end < range.end
        );
      if (result && !analysis.blocked && font.trim() && !boundaryNeedsReview) {
        results.converted += size;
        append(range.start, range.end, result.text, result.encoding);
      } else {
        if (
          range.evidence === 'unknown' ||
          result ||
          (range.encoding &&
            range.encoding !== target &&
            (source === autoDetect || source === range.encoding))
        )
          results.skipped += size;
        else results.unchanged += size;
        append(range.start, range.end);
      }
    }
    preview.push(segment.prefix, output.join(''));
  }

  for (const sourceRun of changedRuns) {
    const targetRun = originalRuns[indices.get(sourceRun)!];
    const parent = targetRun.parentNode!;
    const nodes = childElements(sourceRun);
    const clones = childElements(targetRun);
    const pieces = updates.get(sourceRun)!;
    let pieceIndex = 0;
    for (const [index, node] of nodes.entries()) {
      if (node.localName === 'rPr') continue;
      if (node.localName !== 't') {
        const run = targetRun.cloneNode(false) as Element;
        const props = child(targetRun, 'rPr');
        if (props) run.appendChild(props.cloneNode(true));
        run.appendChild(clones[index].cloneNode(true));
        parent.insertBefore(run, targetRun);
        continue;
      }
      while (pieces[pieceIndex]?.node === node) {
        const piece = pieces[pieceIndex++];
        if (!piece.value) continue;
        const run = targetRun.cloneNode(false) as Element;
        const props = child(targetRun, 'rPr');
        if (props && (!piece.converted || preserveFormatting))
          run.appendChild(props.cloneNode(true));
        if (piece.converted) setRunFont(run, font.trim());
        const text = clones[index].cloneNode(false) as Element;
        text.textContent = piece.value;
        text.setAttributeNS(xmlSpace, 'xml:space', 'preserve');
        run.appendChild(text);
        parent.insertBefore(run, targetRun);
      }
    }
    parent.removeChild(targetRun);
  }

  return {
    xml: serializer.serializeToString(document),
    text: preview.join('') + analysis.trailingSeparator,
    ...results,
  };
}
