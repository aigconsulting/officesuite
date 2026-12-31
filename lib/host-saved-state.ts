import { getEditorApi } from './agent-plugin/editor-bridge';
import { markDocumentDirty, markDocumentSaved } from './unsaved-guard';

/**
 * Whether a Word document holds edits its save host has not received yet.
 *
 * The vendor's own "modified" flag cannot tell: an export does not clear it, so
 * after the first save it stays set for good, and it reports only transitions,
 * so clearing our copy alone would hide the next edit. The position in the edit
 * history answers both questions (checked in the real editor,
 * test/e2e/host-picture.spec.ts).
 */
export type EditHistory = { Index: number; Points: Array<{ Items?: unknown[] }> };
type EventApi = { asc_registerCallback?: (name: string, callback: () => void) => void };

const NO_EDITS = '-1:0';
const savedAt = new WeakMap<object, string>();
const watched = new WeakSet<object>();
const position = (history: EditHistory): string =>
  `${history.Index}:${history.Points[history.Index]?.Items?.length ?? 0}`;

export function editorFrame<Api extends object, Win>(): { api: Api | null; win: Win | null; history?: EditHistory } {
  const api = getEditorApi() as unknown as Api | null;
  const frame = Array.from(document.querySelectorAll('iframe')).find((f) => {
    try {
      return (f.contentWindow as unknown as { editor?: unknown })?.editor === api;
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
  return history ? position(history) !== (savedAt.get(api) ?? NO_EDITS) : null;
}

/** Call it before the export; the returned function records the save once the host has the file. */
export function trackSave(): () => void {
  const { api, history } = editorFrame<EventApi, unknown>();
  if (!api || !history || typeof api.asc_registerCallback !== 'function') return () => {};
  const at = position(history);
  return () => {
    savedAt.set(api, at);
    // Every edit, undo and redo refreshes the undo button; the history is read once the edit is complete.
    if (!watched.has(api)) {
      watched.add(api);
      api.asc_registerCallback!('asc_onCanUndo', () =>
        setTimeout(() => {
          if (getEditorApi() === (api as unknown) && hasUnsavedEdits({ api, history })) markDocumentDirty();
        }, 0),
      );
    }
    // An edit made during the export is not in the file.
    if (position(history) === at) markDocumentSaved();
  };
}
