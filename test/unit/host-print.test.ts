import { afterEach, describe, expect, it, vi } from 'vitest';
import { hostPrintEnabled, installHostPrint } from '../../lib/onlyoffice/guards/host-print';

const PRINT = 'asc_onPrintUrl';

function fakeFrame() {
  const calls: string[] = [];
  const editor = {
    documentTitle: 'Domanda.docx',
    asc_Print(options?: { isDownloadEvent?: boolean }) {
      calls.push('print:' + String(options?.isDownloadEvent));
      // What the SDK does: the Print branch only runs with isDownloadEvent.
      this.processSavedFile('blob:pdf', options?.isDownloadEvent ? PRINT : 'download');
    },
    processSavedFile(url: string, type: unknown) {
      calls.push('vendor:' + url + ':' + String(type));
    },
  };
  return {
    win: { Asc: { editor }, AscCommon: { DownloadType: { Print: PRINT } } } as unknown as Window,
    editor,
    calls,
  };
}

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  window.history.replaceState({}, '', '/');
});

describe('host-managed printing', () => {
  it('stays off unless the host opted in with hostSave and hostPrint', () => {
    vi.spyOn(window, 'parent', 'get').mockReturnValue({ postMessage: vi.fn() } as unknown as Window);
    window.history.replaceState({}, '', '/?hostSave=1&embedOrigin=https://example.com');
    expect(hostPrintEnabled()).toBe(false);
    const { win, editor, calls } = fakeFrame();
    expect(installHostPrint(win)).toBe(false);
    editor.asc_Print({ isDownloadEvent: false });
    expect(calls).toEqual(['print:false', 'vendor:blob:pdf:download']);
  });

  it('turns every print into a print intent and hands the PDF to the host', async () => {
    const postMessage = vi.fn();
    vi.spyOn(window, 'parent', 'get').mockReturnValue({ postMessage } as unknown as Window);
    const buffer = new ArrayBuffer(4);
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => ({ arrayBuffer: async () => buffer })),
    );
    window.history.replaceState({}, '', '/?hostSave=1&hostPrint=1&embedOrigin=https://example.com');
    expect(hostPrintEnabled()).toBe(true);
    const { win, editor, calls } = fakeFrame();
    expect(installHostPrint(win)).toBe(true);
    // Safari: web-apps passes isDownloadEvent=false, which used to download the PDF.
    editor.asc_Print({ isDownloadEvent: false });
    await vi.waitFor(() => expect(postMessage).toHaveBeenCalled());
    expect(calls).toEqual(['print:true']);
    expect(postMessage).toHaveBeenCalledWith(
      { type: 'document:print', fileName: 'Domanda.pdf', buffer },
      'https://example.com',
      [buffer],
    );
  });

  it('leaves downloads and other saved files to the vendor', () => {
    vi.spyOn(window, 'parent', 'get').mockReturnValue({ postMessage: vi.fn() } as unknown as Window);
    window.history.replaceState({}, '', '/?hostSave=1&hostPrint=1&embedOrigin=https://example.com');
    const { win, editor, calls } = fakeFrame();
    installHostPrint(win);
    editor.processSavedFile('blob:x', 'download');
    expect(calls).toEqual(['vendor:blob:x:download']);
  });
});
