import { DOMParser, XMLSerializer, type Element } from '@xmldom/xmldom';

import type { Scope } from '@/office/office-host';

const flat = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const xmlSpace = 'http://www.w3.org/XML/1998/namespace';
const serializer = new XMLSerializer();

function parse(source: string) {
  if (/<!DOCTYPE|<!ENTITY/i.test(source))
    throw new Error('Unsupported XML declarations.');
  return new DOMParser({
    onError: () => {
      throw new Error('Word returned invalid OOXML.');
    },
  }).parseFromString(source, 'application/xml');
}

function documentParts(document: ReturnType<typeof parse>) {
  return Array.from(document.getElementsByTagNameNS(flat, 'part'));
}

function documentBody(document: ReturnType<typeof parse>) {
  const main = documentParts(document).find(
    (part) => part.getAttributeNS(flat, 'name') === '/word/document.xml'
  );
  return main?.getElementsByTagNameNS(word, 'body').item(0);
}

export function rebaseDocument(
  original: string,
  current: string,
  edited: string
) {
  function content(body: Element) {
    const elements = [body, ...Array.from(body.getElementsByTagName('*'))];
    for (const element of elements) {
      for (const attribute of Array.from(element.attributes)) {
        if (
          (attribute.namespaceURI === word &&
            attribute.localName?.startsWith('rsid')) ||
          (attribute.namespaceURI ===
            'http://schemas.microsoft.com/office/word/2010/wordml' &&
            ['paraId', 'textId'].includes(attribute.localName ?? ''))
        ) {
          element.removeAttributeNode(attribute);
        }
      }
    }
    return serializer.serializeToString(body);
  }

  const latest = parse(current);
  const before = documentBody(parse(original));
  const after = documentBody(parse(edited));
  const fresh = documentBody(latest);
  if (
    !before ||
    !after ||
    !fresh ||
    content(before) !== content(fresh.cloneNode(true) as Element)
  ) {
    throw new Error(
      'Word text or formatting changed after preview. Load the range again.'
    );
  }
  fresh.parentNode?.replaceChild(latest.importNode(after, true), fresh);
  return serializer.serializeToString(latest);
}

function childElements(element: Element) {
  return Array.from(element.childNodes).filter(
    (node): node is Element => node.nodeType === 1
  );
}

function containsOnly(element: Element, names: string[]) {
  return childElements(element).every(
    (child) =>
      child.namespaceURI === word && names.includes(child.localName ?? '')
  );
}

export type DocumentPlan = {
  xml: string;
  text: string;
  changed: number;
  unchanged: number;
  warnings: string[];
};

export function planDocument(
  source: string,
  scope: Scope,
  transform: (text: string) => { text: string; warnings: readonly string[] },
  font = ''
): DocumentPlan {
  if (
    source.length > 5_000_000 ||
    new TextEncoder().encode(source).byteLength > 5_000_000
  )
    throw new Error(
      'This range exceeds the 5 MB document conversion limit. Select a smaller range.'
    );
  const document = parse(source);
  const parts = documentParts(document);
  const body = documentBody(document);
  if (!body || !containsOnly(body, ['p', 'sectPr'])) {
    throw new Error(
      'This range contains a table, a content control, or another unsupported structure. Select plain paragraphs.'
    );
  }
  if (
    Array.from(
      document.getElementsByTagNameNS(word, 'documentProtection')
    ).some(
      (element) =>
        !['0', 'false', 'off'].includes(
          element.getAttributeNS(word, 'enforcement') ?? ''
        )
    )
  )
    throw new Error('The document is protected.');
  if (
    scope === 'document' &&
    (body.getElementsByTagNameNS(word, 'sectPr').length > 1 ||
      parts.some((part) =>
        /^\/word\/(?:header|footer|footnotes|endnotes)/.test(
          part.getAttributeNS(flat, 'name') ?? ''
        )
      ))
  )
    throw new Error(
      'Convert smaller selections in documents with multiple sections, headers, footers, or notes.'
    );

  const warnings = new Set<string>();
  const preview: string[] = [];
  let changed = 0;
  let unchanged = 0;

  function update(text: Element, value: string) {
    text.textContent = value;
    text.setAttributeNS(xmlSpace, 'xml:space', 'preserve');
    if (!font.trim()) return;
    const run = text.parentNode as Element;
    let props = childElements(run).find((child) => child.localName === 'rPr');
    if (!props) {
      props = document.createElementNS(word, 'w:rPr');
      run.insertBefore(props, run.firstChild);
    }
    let fonts = childElements(props).find(
      (child) => child.localName === 'rFonts'
    );
    if (!fonts) {
      fonts = document.createElementNS(word, 'w:rFonts');
      const afterStyle = childElements(props).find(
        (child) => child.localName === 'rStyle'
      );
      props.insertBefore(
        fonts,
        afterStyle ? afterStyle.nextSibling : props.firstChild
      );
    }
    for (const attribute of [
      'asciiTheme',
      'hAnsiTheme',
      'eastAsiaTheme',
      'cstheme',
      'csTheme',
    ]) {
      fonts.removeAttributeNS(word, attribute);
    }
    for (const attribute of ['ascii', 'hAnsi', 'eastAsia', 'cs']) {
      fonts.setAttributeNS(word, 'w:' + attribute, font.trim());
    }
  }

  const paragraphs = childElements(body).filter(
    (element) => element.localName === 'p'
  );
  for (const paragraph of paragraphs) {
    const runs = childElements(paragraph).filter(
      (child) => child.localName === 'r'
    );
    if (
      !containsOnly(paragraph, ['pPr', 'r']) ||
      runs.some(
        (run) =>
          !containsOnly(run, ['rPr', 't']) ||
          run.getElementsByTagNameNS(word, 't').length > 1
      ) ||
      paragraph.getElementsByTagNameNS(word, 'sectPr').length
    ) {
      throw new Error(
        'The range contains links, tracked changes, fields, breaks, or other unsupported content. Select plain text within a paragraph.'
      );
    }
    const nodes = runs.flatMap((run) => {
      const text = run.getElementsByTagNameNS(word, 't').item(0);
      return text ? [text] : [];
    });
    const original = nodes.map((node) => node.textContent ?? '').join('');
    const result = transform(original);
    preview.push(result.text);
    result.warnings.forEach((warning) => warnings.add(warning));
    if (result.text === original) {
      unchanged++;
      continue;
    }
    changed++;
    if (nodes.length === 1) {
      update(nodes[0], result.text);
      continue;
    }
    const formatting = nodes.map((node) => {
      const run = node.parentNode as Element;
      const properties = run.getElementsByTagNameNS(word, 'rPr').item(0);
      return properties ? serializer.serializeToString(properties) : '';
    });
    if (new Set(formatting).size !== 1) {
      throw new Error(
        'A changed paragraph crosses different formatting runs. Select one uniformly formatted passage at a time.'
      );
    }
    update(nodes[0], result.text);
    nodes.slice(1).forEach((node) => {
      node.textContent = '';
    });
  }

  return {
    xml: serializer.serializeToString(document),
    text: preview.join('\n'),
    changed,
    unchanged,
    warnings: [...warnings],
  };
}
