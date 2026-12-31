import { readZipEntries, readZipEntry } from 'ranuts/utils';
import type { Page } from '@playwright/test';
import { expect, test } from './lib/l0';
import { buildDocx, toBase64 } from './lib/ooxml';

/**
 * Pictures owned by the host page (document:picture-*, document:gantt-request)
 * in the real editor and through the real protocol: an https parent page,
 * `hostSave=1` and the exact origin. See lib/host-picture.ts.
 */
const HOST = 'https://host.test';
const KEY = 'gantt:0a1b2c3d-0000-4000-8000-000000000001';
const V1 = `${KEY}:00000001`;
const V2 = `${KEY}:00000002`;

declare function post(type: string, payload?: Record<string, unknown>): Promise<any>;
declare const heard: string[];

const hostPage = (editor: string) => `<!doctype html><body style="margin:0"><iframe id="e" src="${editor}"
  style="width:1280px;height:880px;border:0"></iframe><script>
  const heard = [], waiting = new Map(); let n = 0;
  addEventListener('message', (e) => {
    heard.push(e.data && e.data.type);
    const w = waiting.get(e.data && e.data.id);
    if (!w) return;
    waiting.delete(e.data.id);
    if (e.data.type === 'document:error') w[1](new Error(e.data.payload.message));
    else w[0](e.data.payload);
  });
  function post(type, payload = {}) {
    const id = 'm' + ++n;
    return new Promise((ok, ko) => {
      waiting.set(id, [ok, ko]);
      document.getElementById('e').contentWindow.postMessage({ id, type, payload }, '*');
    });
  }</script>`;

const text = (t: string) => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const A4 =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
const BODY = text('First') + text('Chart here') + text('Last') + A4;

/** PNGs of one colour, as the host would send them. */
const images = (page: Page, ...list: Array<[string, number, number]>) =>
  page.evaluate(
    (all) =>
      all.map(([color, width, height]) => {
        const c = Object.assign(document.createElement('canvas'), { width, height });
        const x = c.getContext('2d')!;
        x.fillStyle = color;
        x.fillRect(0, 0, width, height);
        return { src: c.toDataURL('image/png'), width, height };
      }),
    list,
  );
const send = (page: Page, type: string, payload: Record<string, unknown> = {}) =>
  page.evaluate(([t, p]) => post(t as string, p as Record<string, unknown>), [type, payload] as const);
async function open(page: Page, base64: string, readonly = false) {
  await page.evaluate(
    ([b, ro]) => {
      const bytes = Uint8Array.from(atob(b as string), (c) => c.charCodeAt(0));
      return post('document:open-buffer', { fileName: 'chart.docx', buffer: bytes.buffer, readonly: ro });
    },
    [base64, readonly] as const,
  );
}
/** The commands refuse to run until the content is ready. */
const ready = (page: Page) =>
  expect
    .poll(
      () =>
        send(page, 'document:picture-list').then(
          () => 'ready',
          (e) => String(e),
        ),
      { timeout: 60_000 },
    )
    .toBe('ready');
async function save(page: Page) {
  const base64 = await page.evaluate(async () => {
    const saved = await post('document:save', { targetExt: 'DOCX' });
    const bytes = new Uint8Array(await saved.file.arrayBuffer());
    let s = '';
    for (const b of bytes) s += String.fromCharCode(b);
    return btoa(s);
  });
  const bytes = new Uint8Array(Buffer.from(base64, 'base64'));
  const xml = new TextDecoder().decode((await readZipEntry(bytes, 'word/document.xml'))!);
  return {
    base64,
    xml,
    media: readZipEntries(bytes).filter((e) => /media\/./.test(e.name)).length,
    controls: xml.match(/<w:sdt>[\s\S]*?<\/w:sdt>/g) || [],
    text: xml
      .split('</w:p>')
      .map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join(''))
      .filter(Boolean),
  };
}
const extents = (xml: string) => [...xml.matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"/g)].map((m) => [+m[1], +m[2]]);
/** The document model of the real editor. */
const type = (page: Page, value: string) =>
  page
    .frames()
    .find((f) => f.name() === 'frameEditor')!
    .evaluate((v) => {
      const api = (window as any).editor;
      const doc = api.WordControl.m_oLogicDocument;
      doc.RemoveSelection();
      doc.Content[0].MoveCursorToEndPos();
      doc.Content[0].Document_SetThisElementCurrent(true);
      api.asc_enterText([...v].map((c) => c.codePointAt(0)));
    }, value);

// The parent page is served by the test, not by the network: Chromium treats it as public and would not let it
// frame the local server.
test.use({
  launchOptions: { args: ['--disable-features=LocalNetworkAccessChecks,BlockInsecurePrivateNetworkRequests'] },
});

test.describe('host pictures (real editor)', () => {
  test.describe.configure({ timeout: 120_000 });

  test.beforeEach(async ({ page, baseURL }) => {
    const editor = `${baseURL}/editor?embed=1&embedOrigin=${encodeURIComponent(HOST)}&hostSave=1&hostContextMenu=1&hostGantt=1`;
    await page.route(`${HOST}/**`, (route) => route.fulfill({ contentType: 'text/html', body: hostPage(editor) }));
    await page.goto(`${HOST}/`);
    await expect.poll(() => page.evaluate(() => heard.includes('document:ready')), { timeout: 20_000 }).toBe(true);
  });

  test('inserts by text, survives a reopen, and updates only its own pictures', async ({ page }) => {
    await open(page, toBase64(buildDocx('', BODY)));
    await ready(page);
    const inserted = await send(page, 'document:picture-insert', {
      tag: V1,
      images: await images(page, ['#ff0000', 643, 300]),
      after: 'Chart here',
      alt: 'Schedule',
    });
    expect(inserted.tags).toEqual([V1]);
    await send(page, 'document:picture-insert', {
      tag: V1,
      images: await images(page, ['#ff0000', 643, 300]),
      at: 'end',
    });

    const first = await save(page);
    expect(first.text).toEqual(['First', 'Chart here', 'Last']);
    expect(first.controls).toHaveLength(2);
    expect(first.xml.indexOf('<w:sdt>')).toBeGreaterThan(first.xml.indexOf('Chart here'));
    expect(first.xml.indexOf('<w:sdt>')).toBeLessThan(first.xml.indexOf('Last'));
    // Attributes outside the OOXML schema would appear on a picture control.
    expect(first.xml).not.toContain('<w:picture');
    expect(first.xml).toContain('Schedule');

    await open(page, first.base64);
    await ready(page);
    await type(page, ' unsaved');
    const pieces = await images(page, ['#0000ff', 643, 860], ['#00ff00', 643, 200]);
    const updated = await send(page, 'document:picture-update', { key: KEY, tag: V2, images: pieces });
    expect(updated).toEqual({ tags: [V2, V2], updated: 2, unsaved: true });
    // The same version again changes nothing.
    expect((await send(page, 'document:picture-update', { key: KEY, tag: V2, images: pieces })).updated).toBe(0);
    // The cursor stayed where the user was writing.
    await page
      .frames()
      .find((f) => f.name() === 'frameEditor')!
      .evaluate(() => (window as any).editor.asc_enterText([...' text'].map((c) => c.codePointAt(0))));

    const second = await save(page);
    expect(second.text).toEqual(['First unsaved text', 'Chart here', 'Last']);
    expect(second.controls).toHaveLength(2);
    expect(extents(second.controls[0]!)).toHaveLength(2);
    expect(second.media).toBe(2);
    for (const [cx, cy] of extents(second.xml)) {
      // Inside the text area of the page (170 x 257 mm), at the width it had.
      expect(cx).toBeLessThanOrEqual(6_130_000);
      expect(cy).toBeLessThanOrEqual(9_252_000);
    }
  });

  test('tells whether there are edits after the last save', async ({ page }) => {
    await open(page, toBase64(buildDocx('', BODY)));
    await ready(page);
    const unsaved = async () => (await send(page, 'document:picture-list')).unsaved;
    expect(await unsaved()).toBe(false);
    await type(page, ' more');
    expect(await unsaved()).toBe(true);
    await save(page);
    expect(await unsaved()).toBe(false);
    const insert = { tag: V1, images: await images(page, ['#ff0000', 643, 300]), at: 'end' };
    expect((await send(page, 'document:picture-insert', insert)).unsaved).toBe(false);
    expect(await unsaved()).toBe(true);
    await save(page);
    expect(await unsaved()).toBe(false);
    // The host hears of it as well, both when a save settles the edits and at the next one.
    const changes = () => page.evaluate(() => heard.filter((x) => x === 'document:changed').length);
    const before = await changes();
    await type(page, '!');
    expect(await unsaved()).toBe(true);
    await expect.poll(changes).toBe(before + 1);
    await save(page);
    await expect.poll(changes).toBe(before + 2);
    await type(page, '?');
    await expect.poll(changes).toBe(before + 3);
  });

  test('one undo brings back the picture and its version together', async ({ page }) => {
    await open(page, toBase64(buildDocx('', BODY)));
    await ready(page);
    await send(page, 'document:picture-insert', {
      tag: V1,
      images: await images(page, ['#ff0000', 643, 300]),
      at: 'end',
    });
    await send(page, 'document:picture-update', {
      key: KEY,
      tag: V2,
      images: await images(page, ['#0000ff', 643, 100]),
    });
    await page
      .frames()
      .find((f) => f.name() === 'frameEditor')!
      .evaluate(() => (window as any).editor.Undo());
    expect((await send(page, 'document:picture-list')).tags).toEqual([V1]);
    const saved = await save(page);
    const [[cx, cy]] = extents(saved.xml);
    expect(cy / cx).toBeCloseTo(300 / 643, 2);
  });

  test('keeps text typed next to the picture and leaves alone a control without one', async ({ page }) => {
    const control = (tag: string, content: string) =>
      `<w:p><w:sdt><w:sdtPr><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt></w:p>`;
    const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
    await open(page, toBase64(buildDocx('', text('First') + control(V1, run('picture deleted')) + A4)));
    await ready(page);
    expect((await send(page, 'document:picture-list')).tags).toEqual([]);
    const next = await images(page, ['#0000ff', 643, 100]);
    expect((await send(page, 'document:picture-update', { key: KEY, tag: V2, images: next })).updated).toBe(0);

    await send(page, 'document:picture-insert', {
      tag: V1,
      images: await images(page, ['#ff0000', 643, 300]),
      at: 'end',
    });
    await page
      .frames()
      .find((f) => f.name() === 'frameEditor')!
      .evaluate(() => {
        const doc = (window as any).editor.WordControl.m_oLogicDocument;
        const own = doc.GetAllContentControls().find((c: any) => c.GetAllDrawingObjects().length);
        own.MoveCursorToEndPos();
        own.SetThisElementCurrent();
        (window as any).editor.asc_enterText([...'caption'].map((c) => c.codePointAt(0)));
      });
    expect((await send(page, 'document:picture-update', { key: KEY, tag: V2, images: next })).updated).toBe(1);
    const saved = await save(page);
    expect(saved.text).toEqual(['First', 'picture deleted', 'caption']);
    const own = saved.controls.find((c) => c.includes(V2))!;
    expect(own).toContain('caption');
    expect(extents(own)).toHaveLength(1);
    // The SDK types before the picture here; the order is the user's and stays.
    expect(own.indexOf('caption')).toBeLessThan(own.indexOf('<wp:extent'));
  });

  test('refuses a read-only document, a wrong place and invalid pictures', async ({ page }) => {
    await open(page, toBase64(buildDocx('', BODY)));
    await ready(page);
    const good = await images(page, ['#ff0000', 643, 300]);
    const refused = (payload: Record<string, unknown>) =>
      send(page, 'document:picture-insert', payload).then(
        () => 'accepted',
        (e) => String(e),
      );
    expect(await refused({ tag: V1, images: good, after: 'Not there' })).toContain('Text not found');
    expect(await refused({ tag: 'free text', images: good })).toContain('Invalid picture');
    expect(await refused({ tag: V1, images: [{ src: 'https://host.test/a.png', width: 1, height: 1 }] })).toContain(
      'Invalid picture',
    );
    await send(page, 'document:set-readonly', { readonly: true });
    expect(await refused({ tag: V1, images: good })).toContain('readonly');
    await send(page, 'document:set-readonly', { readonly: false });
    expect((await send(page, 'document:picture-list')).tags).toEqual([]);
  });

  test('the Word menu asks the host for a chart, which goes at the cursor', async ({ page }) => {
    await open(page, toBase64(buildDocx('', BODY)));
    await ready(page);
    const editor = page.frameLocator('#e').frameLocator('iframe[name="frameEditor"]');
    const sheet = editor.locator('#editor_sdk');
    await sheet.click({ button: 'right', position: { x: 500, y: 300 } });
    await editor.getByText('Inserisci Gantt…').click();
    await expect.poll(() => page.evaluate(() => heard.includes('document:gantt-request'))).toBe(true);
    const r = await send(page, 'document:picture-insert', {
      tag: V1,
      images: await images(page, ['#ff0000', 643, 300]),
    });
    expect(r.tags).toEqual([V1]);
  });

  test('the Insert tab has a Gantt button that follows the one for charts', async ({ page }) => {
    await open(page, toBase64(buildDocx('', BODY)));
    await ready(page);
    const editor = page.frameLocator('#e').frameLocator('iframe[name="frameEditor"]');
    await editor.locator('a[data-tab="ins"]').click();
    const button = editor.locator('#slot-btn-host-gantt button');
    await expect(button).toBeVisible();
    await expect(button).toHaveText('Gantt');
    await expect(button).toBeEnabled();
    await button.click();
    await expect.poll(() => page.evaluate(() => heard.includes('document:gantt-request'))).toBe(true);
    const r = await send(page, 'document:picture-insert', {
      tag: V1,
      images: await images(page, ['#ff0000', 643, 300]),
    });
    expect(r.tags).toEqual([V1]);

    // With a picture selected both are off: a chart would take its place.
    const chart = editor.locator('#tlbtn-insertchart button').first();
    const sheet = editor.locator('#editor_sdk');
    await sheet.click({ position: { x: 600, y: 250 } });
    await expect(chart).toBeDisabled();
    await expect(button).toBeDisabled();
    await sheet.click({ position: { x: 500, y: 600 } });
    await expect(chart).toBeEnabled();
    await expect(button).toBeEnabled();
  });
});
