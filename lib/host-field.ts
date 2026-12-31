import { isDocumentContentReady, getDocumentOpenError } from './onlyoffice/open-state';
import { getReadonlyMode } from './onlyoffice/readonly';
import { editorFrame } from './host-saved-state';
import type { EditHistory } from './host-saved-state';

/**
 * Short texts of a Word document owned by the host page, such as the name of a
 * company: the host inserts them once and later rewrites them by their tag. Each
 * one is a content control whose tag is `<key>:<version>`.
 *
 * The user can type inside a control. The host reads tag and text of every field
 * and names both in a change, so a text changed in the meantime is left alone.
 *
 * The SDK methods below are internal; they were checked in the real editor
 * (test/e2e/host-field.spec.ts).
 */

const TAG = /^[a-z]+:[A-Za-z0-9-]{1,40}:[a-f0-9]{8}$/;
const MAX_TEXT = 1000;
const MAX_CHANGES = 500;
const INLINE = 2; // c_oAscSdtLevelType.Inline

type Control = {
  GetId: () => string;
  GetTag: () => string | undefined;
  SetTag: (tag: string) => void;
  GetInnerText: () => string;
  SetInnerText: (text: string) => void;
  IsPlaceHolder: () => boolean;
  GetAllDrawingObjects: () => unknown[];
  MoveCursorOutsideForm: (before: boolean) => void;
};
type LogicDocument = {
  GetAllContentControls: () => Control[];
  GetContentControl: () => Control | null;
  RemoveContentControlWrapper: (id: string) => void;
  GetSelectedText?: (clear: boolean, options?: unknown) => string | null;
  IsSelectionUse: () => boolean;
  RemoveSelection: () => void;
  StartAction: (description: number) => void;
  FinalizeAction: () => void;
  Recalculate: () => void;
  UpdateInterface: () => void;
  UpdateSelection: () => void;
};
export type FieldApi = {
  canEdit?: () => unknown;
  WordControl?: { m_oLogicDocument?: LogicDocument };
  asc_AddContentControl: (level: number, pr: unknown) => unknown;
};
type ControlPr = new () => { Tag?: string; Alias?: string };
export type FieldContext = { api: FieldApi; ControlPr: ControlPr; history?: EditHistory };

export type HostField = { tag: string; text: string };
type Change = { from: HostField; to: HostField | null };

const logic = (ctx: FieldContext): LogicDocument => {
  const doc = ctx.api.WordControl?.m_oLogicDocument;
  if (!doc) throw new Error('Editor not ready');
  return doc;
};

/** One line of visible text. */
const validText = (text: unknown): text is string =>
  typeof text === 'string' &&
  text.trim().length > 0 &&
  text.length <= MAX_TEXT &&
  !/[\u0000-\u001f\u007f\u2028\u2029]/.test(text);
const validField = (x: unknown): x is HostField => {
  const f = x as HostField | null | undefined;
  return Boolean(f) && typeof f!.tag === 'string' && TAG.test(f!.tag) && validText(f!.text);
};
/** What the host read before; the text can be anything the user wrote. */
const validRead = (x: unknown): x is HostField => {
  const f = x as HostField | null | undefined;
  return Boolean(f) && typeof f!.tag === 'string' && TAG.test(f!.tag) && typeof f!.text === 'string';
};

const isField = (c: Control): boolean => TAG.test(c.GetTag() || '') && c.GetAllDrawingObjects().length === 0;
/** An emptied control shows a prompt of the editor, which is not a text of the document. */
const textOf = (c: Control): string => (c.IsPlaceHolder() ? '' : c.GetInnerText());
const fieldOf = (c: Control): HostField => ({ tag: c.GetTag() || '', text: textOf(c) });

/** The host fields of the open document, headers and footers included. Host pictures are not fields. */
export const listFields = (ctx: FieldContext): HostField[] =>
  logic(ctx).GetAllContentControls().filter(isField).map(fieldOf);

function requireEditable(ctx: FieldContext): void {
  if (ctx.api.canEdit?.() !== true) throw new Error('Editor unavailable or readonly');
}

function action<T>(doc: LogicDocument, work: () => T): T {
  doc.StartAction(0);
  try {
    return work();
  } finally {
    doc.Recalculate();
    doc.UpdateInterface();
    doc.UpdateSelection();
    doc.FinalizeAction();
  }
}

/** Inserts a field at the cursor, or in place of the selected words of one paragraph. */
export function insertField(ctx: FieldContext, payload: Record<string, unknown>): void {
  const { tag, text, title } = payload;
  if (!validField({ tag, text })) throw new Error('Invalid field');
  requireEditable(ctx);
  const doc = logic(ctx);
  action(doc, () => {
    // Several paragraphs are not a place for one datum: it goes where the selection ends.
    if (doc.IsSelectionUse() && /[\r\n]/.test((doc.GetSelectedText?.(false) || '').replace(/[\r\n]+$/, '')))
      doc.RemoveSelection();
    // Never inside something of the host: right after it.
    const around = doc.GetContentControl();
    if (around && TAG.test(around.GetTag() || '')) around.MoveCursorOutsideForm(false);
    const known = new Set(doc.GetAllContentControls().map((c) => c.GetId()));
    const pr = new ctx.ControlPr();
    pr.Tag = tag as string;
    if (typeof title === 'string' && title.trim()) pr.Alias = title.trim().slice(0, 64);
    ctx.api.asc_AddContentControl(INLINE, pr);
    const control = doc.GetAllContentControls().find((c) => !known.has(c.GetId()));
    if (!control) throw new Error('Place the cursor in the text');
    control.SetInnerText(text as string);
    // The user goes on writing after the datum, not inside it.
    control.MoveCursorOutsideForm(false);
  });
}

/**
 * Applies `changes`, each to every field that still has the tag and the text of
 * `from`: `to` is its new tag and text, or null to leave the text as plain text.
 * All together they are one undo step. Returns how many fields changed.
 */
export function updateFields(ctx: FieldContext, payload: Record<string, unknown>): number {
  const changes = payload.changes as Change[];
  if (
    !Array.isArray(changes) ||
    !changes.length ||
    changes.length > MAX_CHANGES ||
    !changes.every((c) => c && validRead(c.from) && (c.to === null || validField(c.to)))
  )
    throw new Error('Invalid field');
  const doc = logic(ctx);
  const work = doc
    .GetAllContentControls()
    .filter(isField)
    .flatMap((control) => {
      const now = fieldOf(control);
      const change = changes.find((c) => c.from.tag === now.tag && c.from.text === now.text);
      return change ? [{ control, now, to: change.to }] : [];
    });
  if (!work.length) return 0;
  requireEditable(ctx);
  action(doc, () => {
    for (const { control, now, to } of work) {
      if (!to) doc.RemoveContentControlWrapper(control.GetId());
      else {
        if (to.text !== now.text) control.SetInnerText(to.text);
        control.SetTag(to.tag);
      }
    }
  });
  return work.length;
}

export function requireHostFields(format: string): FieldContext {
  if (format.toUpperCase() !== 'DOCX') throw new Error('Unsupported editor format');
  if (!isDocumentContentReady() || getDocumentOpenError() || getReadonlyMode()) {
    throw new Error('Editor unavailable or readonly');
  }
  const { api, win, history } = editorFrame<FieldApi, { AscCommon?: { CContentControlPr?: ControlPr } }>();
  const ControlPr = win?.AscCommon?.CContentControlPr;
  if (!api || typeof ControlPr !== 'function') throw new Error('Field SDK unavailable');
  return { api, ControlPr, history };
}
