import type { OfficeHost, Scope } from '@/office/office-host';

let active: { range: Word.Range; id: number } | undefined;
let nextId = 0;
let queue: Promise<unknown> = Promise.resolve();

function serial<T>(action: () => Promise<T>): Promise<T> {
  const result = queue.then(action);
  queue = result.catch(() => {});
  return result;
}

async function release() {
  if (!active) return;
  const { range } = active;
  active = undefined;
  await Word.run(range, async (context) => {
    range.untrack();
    await context.sync();
  }).catch(() => {});
}

function getRange(context: Word.RequestContext, scope: Scope) {
  return scope === 'document'
    ? context.document.body.getRange()
    : context.document.getSelection();
}

export const wordHost: OfficeHost = {
  read(scope) {
    return serial(async () => {
      await release();
      return Word.run(async (context) => {
        const range = getRange(context, scope);
        range.load('text');
        const xml = range.getOoxml();
        const parentControl = range.parentContentControlOrNullObject;
        const parent = range.parentBody;
        parent.load('type');
        await context.sync();
        if (
          !parentControl.isNullObject ||
          parent.type !== Word.BodyType.mainDoc
        ) {
          throw new Error(
            'Select text in the main document body outside tables and content controls.'
          );
        }
        if (!range.text.trim())
          throw new Error('Select some text in Word first.');
        range.track();
        await context.sync();
        const id = ++nextId;
        active = { range, id };
        return { id, text: range.text, xml: xml.value };
      });
    });
  },
  replace(scope, expected, xml) {
    return serial(async () => {
      const changed =
        'The document or selection changed. Load a new preview before applying.';
      if (active?.id !== expected.id) throw new Error(changed);
      const tracked = active.range;
      try {
        const { rebaseDocument } = await import('@/office/document-plan');
        await Word.run(tracked, async (context) => {
          const range = getRange(context, scope);
          const location = range.compareLocationWith(tracked);
          const current = range.getOoxml();
          await context.sync();
          if (location.value !== Word.LocationRelation.equal)
            throw new Error('The Word selection moved. Load the range again.');
          const replacement = rebaseDocument(expected.xml, current.value, xml);
          range.insertOoxml(replacement, Word.InsertLocation.replace);
          await context.sync();
        });
      } finally {
        await release();
      }
    });
  },
  insert(text) {
    return serial(() =>
      Word.run(async (context) => {
        context.document
          .getSelection()
          .insertText(text, Word.InsertLocation.replace)
          .select(Word.SelectionMode.end);
        await context.sync();
      })
    );
  },
};
