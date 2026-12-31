import { describe, expect, it, vi } from 'vitest';
import { insertField, listFields, updateFields } from '../../lib/host-field';
import type { FieldContext, HostField } from '../../lib/host-field';

// The SDK side is covered in the real editor (test/e2e/host-field.spec.ts); here only the rules of our own.
const TAG = 'dato:partita-iva:00000001';
const NEXT = 'dato:partita-iva:00000002';

function context(list: Array<HostField & { pictures?: number; prompt?: boolean }>, canEdit = true) {
  const StartAction = vi.fn();
  const controls = list.map((f, i) => {
    const c = { ...f };
    return {
      GetId: () => String(i),
      GetTag: () => c.tag,
      SetTag: (tag: string) => void (c.tag = tag),
      GetInnerText: () => c.text,
      SetInnerText: (text: string) => void (c.text = text),
      IsPlaceHolder: () => Boolean(c.prompt),
      GetAllDrawingObjects: () => Array(c.pictures ?? 0).fill({}),
    };
  });
  const doc = {
    StartAction,
    FinalizeAction: vi.fn(),
    Recalculate: vi.fn(),
    UpdateInterface: vi.fn(),
    UpdateSelection: vi.fn(),
    GetAllContentControls: () => controls,
    RemoveContentControlWrapper: (id: string) =>
      void controls.splice(
        controls.findIndex((c) => c.GetId() === id),
        1,
      ),
  };
  const ctx = { api: { canEdit: () => canEdit, WordControl: { m_oLogicDocument: doc } } } as unknown as FieldContext;
  return { ctx, StartAction };
}

describe('host fields', () => {
  it('lists the texts of the host, not its pictures nor the prompt of an emptied control', () => {
    const { ctx } = context([
      { tag: TAG, text: '[VAT]' },
      { tag: 'gantt:abc:00000001', text: '', pictures: 1 },
      { tag: 'somebody else', text: 'x' },
      { tag: TAG, text: 'Your text here', prompt: true },
    ]);
    expect(listFields(ctx)).toEqual([
      { tag: TAG, text: '[VAT]' },
      { tag: TAG, text: '' },
    ]);
  });

  it('changes only the fields still as the host read them, and unlinks on request', () => {
    const { ctx, StartAction } = context([
      { tag: TAG, text: '[VAT]' },
      { tag: TAG, text: 'by hand' },
      { tag: 'dato:sede:00000001', text: 'Roma' },
    ]);
    const changes = [
      { from: { tag: TAG, text: '[VAT]' }, to: { tag: NEXT, text: '01234567890' } },
      { from: { tag: 'dato:sede:00000001', text: 'Roma' }, to: null },
      { from: { tag: TAG, text: 'typed in the meantime' }, to: null },
    ];
    expect(updateFields(ctx, { changes })).toBe(2);
    expect(listFields(ctx)).toEqual([
      { tag: NEXT, text: '01234567890' },
      { tag: TAG, text: 'by hand' },
    ]);
    // Nothing is left to do: the document and its undo history are not touched.
    expect(updateFields(ctx, { changes })).toBe(0);
    expect(StartAction).toHaveBeenCalledTimes(1);
  });

  it('refuses invalid values and a document that cannot be edited', () => {
    const { ctx, StartAction } = context([{ tag: TAG, text: '[VAT]' }], false);
    const from = { tag: TAG, text: '[VAT]' };
    for (const to of [undefined, { tag: 'free', text: 'x' }, { tag: NEXT, text: ' ' }, { tag: NEXT, text: 'a\nb' }])
      expect(() => updateFields(ctx, { changes: [{ from, to }] })).toThrow('Invalid field');
    for (const changes of [undefined, [], [null]])
      expect(() => updateFields(ctx, { changes })).toThrow('Invalid field');
    expect(() => insertField(ctx, { tag: NEXT, text: 'x'.repeat(1001) })).toThrow('Invalid field');
    expect(() => insertField(ctx, { tag: NEXT, text: 'x' })).toThrow('readonly');
    expect(() => updateFields(ctx, { changes: [{ from, to: null }] })).toThrow('readonly');
    expect(StartAction).not.toHaveBeenCalled();
  });
});
