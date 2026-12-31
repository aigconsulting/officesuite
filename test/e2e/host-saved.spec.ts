import type { Page } from '@playwright/test';
import { expect, test } from './lib/l0';
import { buildDocx, buildPptx, buildXlsx, toBase64 } from './lib/ooxml';

/**
 * What the save host hears about unsaved edits (document:changed) in the three
 * real editors. The vendor's own "modified" flag stays set after an export, see
 * lib/host-saved-state.ts.
 */
const HOST = 'https://host.test';

declare function post(type: string, payload?: Record<string, unknown>): Promise<any>;
declare const heard: { ready: boolean; modified: boolean[]; saves: number };

const hostPage = (editor: string) => `<!doctype html><body style="margin:0"><iframe id="e" src="${editor}"
  style="width:1280px;height:880px;border:0"></iframe><script>
  const heard = { ready: false, modified: [], saves: 0 }, waiting = new Map(); let n = 0;
  addEventListener('message', (e) => {
    const { id, type, payload } = e.data || {};
    if (type === 'document:ready') heard.ready = true;
    if (type === 'document:changed') heard.modified.push(payload.modified);
    if (type === 'document:save-request') heard.saves++;
    const w = waiting.get(id);
    if (!w) return;
    waiting.delete(id);
    if (type === 'document:error') w[1](new Error(payload.message));
    else w[0](payload);
  });
  function post(type, payload = {}) {
    const id = 'm' + ++n;
    return new Promise((ok, ko) => {
      waiting.set(id, [ok, ko]);
      document.getElementById('e').contentWindow.postMessage({ id, type, payload }, '*');
    });
  }</script>`;

const frame = (page: Page) => page.frames().find((f) => f.name() === 'frameEditor')!;
const heardLast = (page: Page) => page.evaluate(() => heard.modified.at(-1) ?? false);
const save = (page: Page, targetExt: string) =>
  page.evaluate(async (t) => {
    const { file } = await post('document:save', { targetExt: t });
    let s = '';
    for (const b of new Uint8Array(await file.arrayBuffer())) s += String.fromCharCode(b);
    return btoa(s);
  }, targetExt);

const paragraph = '<w:p><w:r><w:t>First</w:t></w:r></w:p>';
const KINDS = {
  docx: { bytes: () => buildDocx('', paragraph), click: [640, 420] },
  xlsx: { bytes: () => buildXlsx({ rows: [[1]] }), click: [300, 420] },
  pptx: { bytes: () => buildPptx('Title'), click: [480, 218] },
} as const;

test.use({
  launchOptions: { args: ['--disable-features=LocalNetworkAccessChecks,BlockInsecurePrivateNetworkRequests'] },
});

test.describe('unsaved edits told to the save host (real editor)', () => {
  test.describe.configure({ timeout: 120_000 });

  async function open(page: Page, baseURL: string | undefined, kind: keyof typeof KINDS) {
    const editor = `${baseURL}/editor?embed=1&embedOrigin=${encodeURIComponent(HOST)}&hostSave=1`;
    await page.route(`${HOST}/**`, (route) => route.fulfill({ contentType: 'text/html', body: hostPage(editor) }));
    await page.goto(`${HOST}/`);
    await expect.poll(() => page.evaluate(() => heard.ready), { timeout: 20_000 }).toBe(true);
    await page.evaluate(
      ([b, k]) => {
        const bytes = Uint8Array.from(atob(b!), (c) => c.charCodeAt(0));
        return post('document:open-buffer', { fileName: `file.${k}`, buffer: bytes.buffer });
      },
      [toBase64(KINDS[kind].bytes()), kind],
    );
    await expect
      .poll(
        () =>
          frame(page)?.evaluate(() => {
            const api = (window as any).editor ?? (window as any).Asc?.editor;
            return Boolean(api?.isDocumentLoadComplete && api?.isLoadFullApi);
          }),
        { timeout: 60_000 },
      )
      .toBe(true);
    await page.waitForTimeout(1500);
  }
  /** One edit by keyboard, as a user makes it. */
  async function edit(page: Page, kind: keyof typeof KINDS, value: string) {
    const [x, y] = KINDS[kind].click;
    await page.mouse.click(x, y);
    await page.keyboard.type(value);
    if (kind === 'xlsx') await page.keyboard.press('Enter');
  }

  for (const kind of ['docx', 'xlsx', 'pptx'] as const)
    test(`${kind}: a save settles the edits, the next edit is heard`, async ({ page, baseURL }) => {
      await open(page, baseURL, kind);
      expect(await heardLast(page)).toBe(false);
      for (const value of ['one', 'two']) {
        await edit(page, kind, value);
        await expect.poll(() => heardLast(page)).toBe(true);
        await save(page, kind.toUpperCase());
        await expect.poll(() => heardLast(page)).toBe(false);
      }
    });

  test('xlsx: a cell still being written is either in the file or unsaved', async ({ page, baseURL }) => {
    await open(page, baseURL, 'xlsx');
    await edit(page, 'xlsx', '1');
    await page.keyboard.type('4321');
    const written = (await sheetXml(await save(page, 'XLSX'))).includes('4321');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(500);
    expect(await heardLast(page)).toBe(!written);
  });

  test('xlsx: another edit after an undo is unsaved', async ({ page, baseURL }) => {
    await open(page, baseURL, 'xlsx');
    await edit(page, 'xlsx', '11');
    await save(page, 'XLSX');
    await expect.poll(() => heardLast(page)).toBe(false);
    await page.keyboard.press('Control+z');
    await edit(page, 'xlsx', '22');
    await expect.poll(() => heardLast(page)).toBe(true);
  });
});

async function sheetXml(base64: string): Promise<string> {
  const { readZipEntry } = await import('ranuts/utils');
  const bytes = new Uint8Array(Buffer.from(base64, 'base64'));
  return new TextDecoder().decode((await readZipEntry(bytes, 'xl/worksheets/sheet1.xml'))!);
}
