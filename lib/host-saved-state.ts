import { getEditorApi } from './agent-plugin/editor-bridge';
import { markDocumentDirty, markDocumentSaved } from './unsaved-guard';

/**
 * Whether a document (Word, Excel or PowerPoint) holds edits its save host has not received yet.
 *
 * The vendor's own "modified" flag cannot tell: an export does not clear it, so
 * after the first save it stays set for good, and it reports only transitions,
 * so clearing our copy alone would hide the next edit. The position in the edit
 * history answers both questions (checked in the real editor,
 * test/e2e/host-picture.spec.ts).
 */
export type EditHistory = { Index: number; Points: Array<{ Items?: unknown[] }> };
type EventApi = { asc_registerCallback?: (name: string, callback: () => void) => void };

/**
 * The last edit and how much of it there is. The edit itself, not its number: an
 * undo followed by another edit gets back to the same number.
 */
type Position = { point: unknown; items: number };
const savedAt = new WeakMap<object, Position>();
const watched = new WeakSet<object>();
const position = (history: EditHistory): Position => {
  const point = history.Points[history.Index];
  return { point, items: point?.Items?.length ?? 0 };
};
const same = (a: Position, b: Position | undefined): boolean => a.point === b?.point && a.items === (b?.items ?? 0);
/** Every edit, undo and redo refreshes the undo button; the name of the event depends on the editor. */
const UNDO_EVENTS = ['asc_onCanUndo', 'asc_onCanUndoChanged'];

export function editorFrame<Api extends object, Win>(): { api: Api | null; win: Win | null; history?: EditHistory } {
  const api = getEditorApi() as unknown as Api | null;
  const frame = Array.from(document.querySelectorAll('iframe')).find((f) => {
    try {
      // The spreadsheet editor has its api only in `Asc.editor`.
      const win = f.contentWindow as unknown as { editor?: unknown; Asc?: { editor?: unknown } } | null;
      return Boolean(api) && (win?.editor ?? win?.Asc?.editor) === api;
    } catch {
      return false;
    }
  });
  const win = (frame?.contentWindow as unknown as Win) || null;
  const history = (win as { AscCommon?: { History?: EditHistory } } | null)?.AscCommon?.History;
  return { api, win, history: Array.isArray(history?.Points) ? history : undefined };
}

/** Edits made after the last file given to the host, or null when the editor does not say. */
export function hasUnsavedEdits({ api, history }: { api: object; history?: EditHistory }): boolean | null {
  return history ? !same(position(history), savedAt.get(api)) : null;
}

/** Call it before the export; the returned function records the save once the host has the file. */
export function trackSave(): () => void {
  const { api, history } = editorFrame<EventApi, unknown>();
  if (!api || !history || typeof api.asc_registerCallback !== 'function') return () => {};
  const at = position(history);
  return () => {
    savedAt.set(api, at);
    // The history is read once the edit is complete.
    if (!watched.has(api)) {
      watched.add(api);
      const check = () =>
        setTimeout(() => {
          if (getEditorApi() === (api as unknown) && hasUnsavedEdits({ api, history })) markDocumentDirty();
        }, 0);
      for (const event of UNDO_EVENTS) api.asc_registerCallback!(event, check);
    }
    // An edit made during the export is not in the file.
    if (same(position(history), at)) markDocumentSaved();
  };
}
