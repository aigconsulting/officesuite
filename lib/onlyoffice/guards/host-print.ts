import { hostSaveOrigin } from '../../host-save';

/**
 * Host-managed printing (opt-in with `?hostPrint=1` next to `hostSave=1`).
 *
 * The vendor prints by rendering a PDF and loading it into a hidden iframe
 * inside the editor frame. Inside a host page that embeds us in a sandboxed
 * iframe this cannot work: print() is ignored without `allow-modals`, the
 * browser PDF viewer is blocked in sandboxed frames, and on Safari (where the
 * web-apps layer passes isDownloadEvent=false) the vendor does not even try and
 * downloads the PDF instead -- which in host mode surfaces as "File saved
 * successfully: <name>.pdf" when the user asked to print.
 *
 * So in host mode every print request is turned into a print intent (forced
 * isDownloadEvent, so the SDK takes its Print branch on every browser) and the
 * finished PDF is handed to the host page as a `document:print` message. The
 * host, which is not sandboxed, prints it. The vendor print iframe is skipped.
 */
export function hostPrintEnabled(): boolean {
  if (!hostSaveOrigin()) return false;
  return new URLSearchParams(window.location.search).get('hostPrint') === '1';
}

type PrintOptions = { isDownloadEvent?: boolean } | null | undefined;
type PrintApi = {
  asc_Print?: (options?: PrintOptions) => unknown;
  processSavedFile?: (url: string, type: unknown, extra?: unknown) => unknown;
  documentTitle?: string;
};

export function installHostPrint(win: Window): boolean {
  const printWin = win as unknown as {
    Asc?: { editor?: PrintApi };
    editor?: PrintApi;
    AscCommon?: { DownloadType?: { Print?: unknown } };
    __ooHostPrintPatched?: boolean;
  };
  if (printWin.__ooHostPrintPatched) return true;
  if (!hostPrintEnabled()) return false;
  const api = printWin.Asc?.editor || printWin.editor;
  const printType = printWin.AscCommon?.DownloadType?.Print;
  if (
    !api ||
    printType === undefined ||
    typeof api.asc_Print !== 'function' ||
    typeof api.processSavedFile !== 'function'
  )
    return false;
  const origin = hostSaveOrigin()!;
  const origPrint = api.asc_Print;
  const origProcess = api.processSavedFile;
  api.asc_Print = function (options?: PrintOptions) {
    if (options && typeof options === 'object') options.isDownloadEvent = true;
    return origPrint.call(this, options);
  };
  api.processSavedFile = function (url: string, type: unknown, extra?: unknown) {
    if (type !== printType) return origProcess.call(this, url, type, extra);
    const title = String(this.documentTitle || 'document').replace(/\.[^/.]+$/, '');
    void fetch(url)
      .then((r) => r.arrayBuffer())
      .then((buffer) => {
        window.parent.postMessage({ type: 'document:print', fileName: `${title}.pdf`, buffer }, origin, [buffer]);
      })
      .catch((error: unknown) => console.error('[OO] host print failed:', error));
    return undefined;
  };
  printWin.__ooHostPrintPatched = true;
  console.log('[OO] host print installed (print requests go to the host page as a PDF)');
  return true;
}
