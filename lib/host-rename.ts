import { hostSaveOrigin } from './host-save';

/**
 * Host-managed renaming (opt-in with `?hostRename=1` next to `hostSave=1`).
 *
 * The host page owns the file name: it keeps the document in its own storage.
 * With this flag the editor offers File -> Rename (the vendor shows it only
 * when `events.onRequestRename` is set) and hands the new name to the host as
 * a `document:rename-request` message. The host stores it and answers with
 * `document:set-title`, which updates the title shown by the editor; the same
 * message keeps the editor in step when the host renames the file itself.
 */
export function hostRenameEnabled(): boolean {
  if (!hostSaveOrigin()) return false;
  return new URLSearchParams(window.location.search).get('hostRename') === '1';
}

const listeners = new Set<(title: string) => void>();

export function onRenameRequest(listener: (title: string) => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

/** A name for the host: trimmed, one line, at most 200 characters, no extension. */
export function cleanTitle(value: unknown, extension = ''): string | null {
  if (typeof value !== 'string') return null;
  let title = value.replace(/[\r\n\t]+/g, ' ').trim();
  const ext = extension.replace(/^\./, '').toLowerCase();
  if (ext && title.toLowerCase().endsWith('.' + ext)) title = title.slice(0, -(ext.length + 1)).trim();
  title = title.slice(0, 200).trim();
  return title || null;
}

/** The vendor's onRequestRename event: forwarded to the host, the title changes when the host confirms. */
export function requestRename(event: unknown, extension: string): void {
  const title = cleanTitle((event as { data?: unknown } | null)?.data, extension);
  if (title) for (const listener of listeners) listener(title);
}

type MetaEditor = { setMetaData?: (meta: { title: string }) => void };

/** Shows a new title in the editor header and File menu (title + extension, as at mount). */
export function setEditorTitle(editor: MetaEditor | undefined, value: unknown, extension: string): boolean {
  const title = cleanTitle(value, extension);
  if (!title || !editor?.setMetaData) return false;
  const ext = extension.replace(/^\./, '');
  editor.setMetaData({ title: ext ? `${title}.${ext}` : title });
  return true;
}
