import { afterEach, describe, expect, it, vi } from 'vitest';

const saveFileToDisk = vi.fn(async () => undefined);
vi.mock('@ranuts/converter', async (importOriginal) => ({
  ...(await importOriginal<typeof import('@ranuts/converter')>()),
  saveFileToDisk,
}));

const ORIGIN = 'https://host.example';

function hostPage(query: string) {
  const postMessage = vi.fn();
  vi.spyOn(window, 'parent', 'get').mockReturnValue({ postMessage } as unknown as Window);
  window.history.replaceState({}, '', '/editor?embed=1&hostSave=1&embedOrigin=' + ORIGIN + query);
  return postMessage;
}

async function exportFromEditor(name: string, bytes: number[]) {
  const frame = document.createElement('iframe');
  document.body.appendChild(frame);
  await import('../../lib/onlyoffice/save-stream');
  const buffer = new Uint8Array(bytes).buffer;
  window.dispatchEvent(
    new MessageEvent('message', {
      data: { type: 'onlyoffice-file-stream', fileName: name, fileType: name.split('.').pop(), buffer },
      source: frame.contentWindow,
    }),
  );
  await vi.waitFor(() => expect(saveFileToDisk.mock.calls.length + postCount()).toBeGreaterThan(0));
  frame.remove();
}

let postCount = () => 0;

afterEach(() => {
  vi.restoreAllMocks();
  saveFileToDisk.mockClear();
  vi.resetModules();
  window.history.replaceState({}, '', '/');
});

describe('host-managed downloads', () => {
  it('is off without hostDownload, and off without hostSave', async () => {
    const { hostDownloadEnabled } = await import('../../lib/host-download');
    hostPage('');
    expect(hostDownloadEnabled()).toBe(false);
    window.history.replaceState({}, '', '/editor?embed=1&hostDownload=1');
    expect(hostDownloadEnabled()).toBe(false);
    hostPage('&hostDownload=1');
    expect(hostDownloadEnabled()).toBe(true);
  });

  it('hands an exported file to the host page instead of downloading it inside the frame', async () => {
    const postMessage = hostPage('&hostDownload=1');
    postCount = () => postMessage.mock.calls.filter(([m]) => m?.type === 'document:download').length;
    await exportFromEditor('Domanda.pdf', [37, 80, 68, 70]);
    expect(saveFileToDisk).not.toHaveBeenCalled();
    const [message, origin, transfer] = postMessage.mock.calls.find(([m]) => m?.type === 'document:download')!;
    expect(origin).toBe(ORIGIN);
    expect(message.fileName).toMatch(/\.pdf$/);
    expect(Array.from(new Uint8Array(message.buffer))).toEqual([37, 80, 68, 70]);
    expect(transfer).toEqual([message.buffer]);
  });

  it('keeps the in-frame download for hosts that did not opt in', async () => {
    const postMessage = hostPage('');
    postCount = () => postMessage.mock.calls.filter(([m]) => m?.type === 'document:download').length;
    await exportFromEditor('Domanda.pdf', [1, 2, 3]);
    // Earlier module instances keep their listener after resetModules: assert the call, not the count.
    expect(saveFileToDisk).toHaveBeenCalledWith(expect.any(File), 'Domanda.pdf');
    expect(postCount()).toBe(0);
  });
});
