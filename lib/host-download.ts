import { hostSaveOrigin } from './host-save';

/**
 * Host-managed downloads (opt-in with `?hostDownload=1` next to `hostSave=1`).
 *
 * File -> Download as / Save as converts inside the editor and only then saves
 * the bytes. In a host page the editor runs in a cross-origin sandboxed iframe,
 * and by that time the click's user activation has expired: browsers drop a
 * download started from such a frame without a gesture (Safari silently, Chrome
 * with a console warning), while the success toast was still shown. With this
 * flag the finished file goes to the host page as a `document:download`
 * message instead, and the host, which is the top-level page, downloads it.
 */
export function hostDownloadEnabled(): boolean {
  if (!hostSaveOrigin()) return false;
  return new URLSearchParams(window.location.search).get('hostDownload') === '1';
}

/** Hands an exported file to the host page; false when host downloads are off. */
export async function requestHostDownload(file: File): Promise<boolean> {
  const origin = hostSaveOrigin();
  if (!origin || !hostDownloadEnabled()) return false;
  const buffer = await file.arrayBuffer();
  window.parent.postMessage({ type: 'document:download', fileName: file.name, mimeType: file.type, buffer }, origin, [
    buffer,
  ]);
  return true;
}
