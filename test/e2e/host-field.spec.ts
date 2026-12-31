import { readZipEntries, readZipEntry } from 'ranuts/utils';
import type { Page } from '@playwright/test';
import { expect, test } from './lib/l0';
import { buildDocx, toBase64 } from './lib/ooxml';

/**
 * Texts owned by the host page (document:field-*) in the real editor and through
 * the real protocol, as in host-picture.spec.ts. See lib/host-field.ts.
 */
const HOST = 'https://host.test';
const VAT = 'dato:partita-iva';
const NAME = 'dato:ragione-sociale';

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

const run = (t: string, pr = '') => `<w:r>${pr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const paragraph = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`;
const BOLD = '<w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>';
const field = (tag: string, t: string) =>
  `<w:sdt><w:sdtPr><w:alias w:val="VAT number"/><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${run(t, BOLD)}</w:sdtContent></w:sdt>`;
const A4 =
  '<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="500" w:footer="0" w:gutter="0"/></w:sectPr>';

const send = (page: Page, type: string, payload: Record<string, unknown> = {}) =>
  page.evaluate(([t, p]) => post(t as string, p as Record<string, unknown>), [type, payload] as const);
const refused = (page: Page, type: string, payload: Record<string, unknown>) =>
  send(page, type, payload).then(
    () => 'accepted',
    (e) => String(e),
  );
async function open(page: Page, base64: string) {
  await page.evaluate((b) => {
    const bytes = Uint8Array.from(atob(b), (c) => c.charCodeAt(0));
    return post('document:open-buffer', { fileName: 'field.docx', buffer: bytes.buffer, readonly: false });
  }, base64);
  await expect.poll(() => refused(page, 'document:field-list', {}), { timeout: 60_000 }).toBe('accepted');
}
async function save(page: Page) {
  const base64 = await page.evaluate(async () => {
    const saved = await post('document:save', { targetExt: 'DOCX' });
    const bytes = new Uint8Array(await saved.file.arrayBuffer());
    let s = '';
    for (const b of bytes) s += String.fromCharCode(b);
    return btoa(s);
  });
  const bytes = new Uint8Array(Buffer.from(base64, 'base64'));
  const part = async (name: string) => new TextDecoder().decode((await readZipEntry(bytes, name))!);
  const xml = await part('word/document.xml');
  const header = readZipEntries(bytes).find((e) => /^word\/header\d*\.xml$/.test(e.name) && e.name);
  return {
    base64,
    xml,
    header: header ? await part(header.name) : '',
    controls: xml.match(/<w:sdt>[\s\S]*?<\/w:sdt>/g) || [],
    text: xml
      .split('</w:p>')
      .map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join(''))
      .filter(Boolean),
  };
}
const frame = (page: Page) => page.frames().find((f) => f.name() === 'frameEditor')!;
/** Puts the cursor `from` characters into a paragraph, or selects up to `to`. */
const cursor = (page: Page, at: number, from: number, to = from) =>
  frame(page).evaluate(
    ([p, a, b]) => {
      const doc = (window as any).editor.WordControl.m_oLogicDocument;
      doc.RemoveSelection();
      doc.Content[p!].MoveCursorToStartPos();
      doc.Content[p!].Document_SetThisElementCurrent(true);
      for (let k = 0; k < a!; k++) doc.MoveCursorRight(false, false);
      for (let k = a!; k < b!; k++) doc.MoveCursorRight(true, false);
    },
    [at, from, to],
  );
const type = (page: Page, value: string) =>
  frame(page).evaluate((v) => (window as any).editor.asc_enterText([...v].map((c) => c.codePointAt(0))), value);

test.use({
  launchOptions: { args: ['--disable-features=LocalNetworkAccessChecks,BlockInsecurePrivateNetworkRequests'] },
});

test.describe('host fields (real editor)', () => {
  test.describe.configure({ timeout: 120_000 });

  test.beforeEach(async ({ page, baseURL }) => {
    const editor = `${baseURL}/editor?embed=1&embedOrigin=${encodeURIComponent(HOST)}&hostSave=1&hostContextMenu=1&hostGantt=1&hostFields=1`;
    await page.route(`${HOST}/**`, (route) => route.fulfill({ contentType: 'text/html', body: hostPage(editor) }));
    await page.goto(`${HOST}/`);
    await expect.poll(() => page.evaluate(() => heard.includes('document:ready')), { timeout: 20_000 }).toBe(true);
  });

  test('updates every copy, header included, and nothing the user wrote', async ({ page }) => {
    const header = `</w:t></w:r>${field(`${NAME}:00000001`, '[NAME]')}<w:r><w:t>`;
    const body =
      paragraph(run('Number '), field(`${VAT}:00000001`, '[VAT]'), run(' of the company')) +
      paragraph(run('Again '), field(`${VAT}:00000001`, 'typed by hand')) +
      paragraph(run('Last'));
    await open(page, toBase64(buildDocx('', body + A4, { headerText: header })));
    const read = await send(page, 'document:field-list');
    expect(read.unsaved).toBe(false);
    expect(read.fields).toHaveLength(3);
    expect(read.fields).toEqual(
      expect.arrayContaining([
        { tag: `${NAME}:00000001`, text: '[NAME]' },
        { tag: `${VAT}:00000001`, text: '[VAT]' },
        { tag: `${VAT}:00000001`, text: 'typed by hand' },
      ]),
    );
    await cursor(page, 2, 4);
    await type(page, ' one');
    const changes = [
      { from: { tag: `${VAT}:00000001`, text: '[VAT]' }, to: { tag: `${VAT}:00000002`, text: '01234567890' } },
      {
        from: { tag: `${NAME}:00000001`, text: '[NAME]' },
        to: { tag: `${NAME}:00000002`, text: 'Rossi & Figli S.r.l.' },
      },
    ];
    const done = await send(page, 'document:field-update', { changes });
    expect(done).toMatchObject({ updated: 2, unsaved: true });
    expect((await send(page, 'document:field-update', { changes })).updated).toBe(0);
    // The cursor stayed where the user was writing.
    await type(page, ' more');

    const saved = await save(page);
    expect(saved.text).toEqual(['Number 01234567890 of the company', 'Again typed by hand', 'Last one more']);
    expect(saved.header).toContain('Rossi &amp; Figli S.r.l.');
    expect(saved.controls[0]).toContain(`${VAT}:00000002`);
    expect(saved.controls[0]).toContain('VAT number');
    expect(saved.controls[0]).toMatch(/<w:b\b/);
    expect(saved.controls[0]).toMatch(/ff0000/i);

    await open(page, saved.base64);
    expect((await send(page, 'document:field-list')).fields).toEqual(expect.arrayContaining(done.fields));

    // Both changes are one step back.
    const back = { from: changes[0]!.to, to: { tag: `${VAT}:00000003`, text: '99999999999' } };
    const other = { from: changes[1]!.to, to: { tag: `${NAME}:00000003`, text: 'Bianchi' } };
    expect((await send(page, 'document:field-update', { changes: [back, other] })).updated).toBe(2);
    await frame(page).evaluate(() => (window as any).editor.Undo());
    expect((await send(page, 'document:field-list')).fields).toEqual(expect.arrayContaining(done.fields));
  });

  test('takes the place of the selected words and never nests', async ({ page }) => {
    await open(
      page,
      toBase64(buildDocx('', paragraph(run('The '), run('[VAT]', BOLD), run(' here')) + paragraph(run('Second')) + A4)),
    );
    await cursor(page, 0, 4, 9);
    const first = { tag: `${VAT}:00000001`, text: '01234567890' };
    expect((await send(page, 'document:field-insert', { ...first, title: 'VAT number' })).fields).toEqual([first]);
    // Right after the field: the text goes outside, and so does the next field.
    await type(page, ',');
    const second = { tag: `${NAME}:00000001`, text: 'Rossi' };
    await cursor(page, 0, 8);
    expect((await send(page, 'document:field-insert', second)).fields).toEqual([first, second]);
    const saved = await save(page);
    expect(saved.text).toEqual(['The 01234567890Rossi, here', 'Second']);
    expect(saved.controls).toHaveLength(2);
    expect(saved.controls[0]).toMatch(/<w:b\b/);
    expect(saved.controls[0]).not.toContain('showingPlcHdr');
  });

  test('a selection across paragraphs is kept', async ({ page }) => {
    await open(page, toBase64(buildDocx('', paragraph(run('First')) + paragraph(run('Second')) + A4)));
    await cursor(page, 0, 2, 9);
    await send(page, 'document:field-insert', { tag: `${NAME}:00000001`, text: 'Rossi' });
    const saved = await save(page);
    expect(saved.text.join('|').replace('Rossi', '')).toBe('First|Second');
    expect(saved.text.join('|')).toContain('Rossi');
  });

  test('goes after a text written once, also past another field', async ({ page }) => {
    const body =
      paragraph(run('The company '), field(`${NAME}:00000001`, 'Rossi'), run(', VAT num'), run('ber and seat', BOLD)) +
      paragraph(run('seat of others'));
    await open(page, toBase64(buildDocx('', body + A4)));
    const vat = { tag: `${VAT}:00000001`, text: '01234567890' };
    expect(await refused(page, 'document:field-insert', { ...vat, after: 'seat' })).toContain('more than once');
    expect(await refused(page, 'document:field-insert', { ...vat, after: 'nowhere' })).toContain('Text not found');
    await send(page, 'document:field-insert', { ...vat, after: 'VAT number' });
    await frame(page).evaluate(() => (window as any).editor.Undo());
    expect((await send(page, 'document:field-list')).fields).toHaveLength(1);
    await send(page, 'document:field-insert', { ...vat, after: 'VAT number' });
    const saved = await save(page);
    expect(saved.text).toEqual(['The company Rossi, VAT number 01234567890 and seat', 'seat of others']);
    expect(saved.controls).toHaveLength(2);
  });

  test('unlinks a field leaving its text, and reads an emptied one as empty', async ({ page }) => {
    const body = paragraph(run('A '), field(`${VAT}:00000001`, 'by hand'), run(' z')) + paragraph(run('B'));
    await open(page, toBase64(buildDocx('', body + A4)));
    const from = { tag: `${VAT}:00000001`, text: 'by hand' };
    const r = await send(page, 'document:field-update', { changes: [{ from, to: null }] });
    expect(r).toMatchObject({ updated: 1, fields: [] });
    await cursor(page, 1, 1);
    await send(page, 'document:field-insert', { tag: `${NAME}:00000001`, text: 'x' });
    await frame(page).evaluate(() => {
      const doc = (window as any).editor.WordControl.m_oLogicDocument;
      doc.ClearContentControl(doc.GetAllContentControls()[0].GetId());
    });
    const empty = { tag: `${NAME}:00000001`, text: '' };
    expect((await send(page, 'document:field-list')).fields).toEqual([empty]);
    const to = { tag: `${NAME}:00000001`, text: 'Rossi' };
    expect((await send(page, 'document:field-update', { changes: [{ from: empty, to }] })).fields).toEqual([to]);
    expect((await save(page)).text).toEqual(['A by hand z', 'BRossi']);
  });

  test('refuses a read-only document and invalid texts', async ({ page }) => {
    await open(page, toBase64(buildDocx('', paragraph(run('First')) + A4)));
    const good = { tag: `${VAT}:00000001`, text: '01234567890' };
    expect(await refused(page, 'document:field-insert', { ...good, tag: 'free text' })).toContain('Invalid field');
    expect(await refused(page, 'document:field-insert', { ...good, text: 'two\nlines' })).toContain('Invalid field');
    await send(page, 'document:set-readonly', { readonly: true });
    expect(await refused(page, 'document:field-insert', good)).toContain('readonly');
    await send(page, 'document:set-readonly', { readonly: false });
    expect((await send(page, 'document:field-list')).fields).toEqual([]);
  });

  test('the Word menu and the Insert tab ask the host for a datum', async ({ page }) => {
    await open(page, toBase64(buildDocx('', paragraph(run('First')) + A4)));
    const editor = page.frameLocator('#e').frameLocator('iframe[name="frameEditor"]');
    const asked = () => page.evaluate(() => heard.filter((x) => x === 'document:field-request').length);
    await editor.locator('#editor_sdk').click({ button: 'right', position: { x: 500, y: 300 } });
    await expect(editor.getByText('Inserisci Gantt…')).toBeVisible();
    await editor.getByText('Inserisci dato…').click();
    await expect.poll(asked).toBe(1);
    await editor.locator('a[data-tab="ins"]').click();
    const button = editor.locator('#slot-btn-host-field button');
    await expect(button).toHaveText('Dato');
    await expect(editor.locator('#slot-btn-host-gantt button')).toBeVisible();
    await button.click();
    await expect.poll(asked).toBe(2);
  });
});
