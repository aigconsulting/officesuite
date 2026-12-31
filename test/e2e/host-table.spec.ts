import { readZipEntry } from 'ranuts/utils';
import type { Page } from '@playwright/test';
import { expect, test } from './lib/l0';
import { buildDocx, toBase64 } from './lib/ooxml';

/**
 * Tables owned by the host page (document:table-*) in the real editor and through
 * the real protocol, as in host-picture.spec.ts. See lib/host-table.ts.
 */
const HOST = 'https://host.test';
const KEY = 'foglio:0a1b2c3d-0000-4000-8000-000000000001:11112222';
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

const run = (t: string, pr = '') => `<w:r>${pr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const paragraph = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`;
const heading = (t: string) => `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${run(t)}</w:p>`;
const wordTable = (...rows: string[][]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid>${rows[0]!.map(() => '<w:gridCol w:w="3000"/>').join('')}</w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map((t) => `<w:tc><w:tcPr/>${paragraph(run(t))}</w:tc>`).join('')}</w:tr>`)
    .join('')}</w:tbl>`;
const linked = (tag: string, ...rows: string[][]) =>
  `<w:sdt><w:sdtPr><w:alias w:val="Budget"/><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${wordTable(...rows)}</w:sdtContent></w:sdt>`;
/** A budget with a title row merged across, a cell merged down and amounts on the right. */
const BUDGET = {
  cells: [
    [{ text: 'Item' }, { text: 'Detail' }, { text: 'Amount', right: true }],
    [{ text: 'Works & <plants>' }, { text: 'Building' }, { text: '1.000,00 \u20ac', right: true }],
    [{ text: '' }, { text: 'Plants' }, { text: '500,00 \u20ac', right: true }],
    [{ text: 'Total', bold: true }, { text: '' }, { text: '1.500,00 \u20ac', right: true, bold: true }],
  ],
  merges: [
    { row: 1, column: 0, rows: 2, columns: 1 },
    { row: 3, column: 0, rows: 1, columns: 2 },
  ],
  headerRows: 1,
  widths: [40, 35, 25],
  size: 20,
  fill: 'E6F0FA',
};
const BUDGET_ROWS = [
  ['Item', 'Detail', 'Amount'],
  ['Works & <plants>', 'Building', '1.000,00 \u20ac'],
  ['', 'Plants', '500,00 \u20ac'],
  ['Total', '1.500,00 \u20ac'],
];
const A4 =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="500" w:footer="0" w:gutter="0"/></w:sectPr>';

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
    return post('document:open-buffer', { fileName: 'table.docx', buffer: bytes.buffer, readonly: false });
  }, base64);
  await expect.poll(() => refused(page, 'document:table-list', {}), { timeout: 60_000 }).toBe('accepted');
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
  const xml = new TextDecoder().decode((await readZipEntry(bytes, 'word/document.xml'))!);
  return {
    base64,
    xml,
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

test.describe('host tables (real editor)', () => {
  test.describe.configure({ timeout: 120_000 });

  test.beforeEach(async ({ page, baseURL }) => {
    const editor = `${baseURL}/editor?embed=1&embedOrigin=${encodeURIComponent(HOST)}&hostSave=1&hostContextMenu=1&hostGantt=1&hostFields=1&hostTables=1`;
    await page.route(`${HOST}/**`, (route) => route.fulfill({ contentType: 'text/html', body: hostPage(editor) }));
    await page.goto(`${HOST}/`);
    await expect.poll(() => page.evaluate(() => heard.includes('document:ready')), { timeout: 20_000 }).toBe(true);
  });

  test('a table inserted after a text keeps its look, texts and tag in the saved file', async ({ page }) => {
    await open(page, toBase64(buildDocx('', heading('Costs') + paragraph(run('The budget:')) + heading('Next') + A4)));
    const insert = { tag: V1, title: 'Budget', table: BUDGET, after: 'The budget' };
    const r = await send(page, 'document:table-insert', insert);
    expect(r).toMatchObject({ tables: [{ tag: V1, rows: BUDGET_ROWS }], unsaved: false });
    // The cursor waits below the table.
    await type(page, 'Below ');
    const saved = await save(page);
    expect(saved.text.slice(0, 2)).toEqual(['Costs', 'The budget:']);
    expect(saved.text.slice(-1)).toEqual(['Below Next']);
    const [control] = saved.controls;
    expect(control).toContain(`w:val="${V1}"`);
    expect(control).toContain('<w:tblHeader');
    expect(control!.match(/<w:gridSpan w:val="2"/g)).toHaveLength(1);
    expect(control!.match(/<w:vMerge/g)).toHaveLength(2);
    expect(control).toMatch(/w:fill="e6f0fa"/i);
    expect(control!.match(/<w:jc w:val="(?:right|end)"/g)).toHaveLength(4);
    // One paragraph in each cell, merged ones included.
    expect(control!.match(/<w:p[ >]/g)).toHaveLength(control!.match(/<w:tc>/g)!.length);
    expect(control!.match(/<w:tbl>/g)).toHaveLength(1);
    expect(control!.split('</w:tbl>')[1]).not.toContain('<w:p');

    await open(page, saved.base64);
    expect((await send(page, 'document:table-list')).tables).toEqual([{ tag: V1, rows: BUDGET_ROWS }]);
  });

  test('replaces a table while the user writes, in one step back', async ({ page }) => {
    const rows = [
      ['Item', 'Amount'],
      ['Machine', '10'],
    ];
    const by = [
      ['Item', 'Amount'],
      ['Machine', 'by hand'],
    ];
    const body =
      paragraph(run('First')) +
      linked(V1, ...rows) +
      paragraph(run('Middle')) +
      linked(V1, ...by) +
      paragraph(run('Last'));
    await open(page, toBase64(buildDocx('', body + A4)));
    const before = (await send(page, 'document:table-list')).tables;
    expect(before).toEqual([
      { tag: V1, rows },
      { tag: V1, rows: by },
    ]);
    await cursor(page, 0, 5);
    await type(page, ' one');
    const change = { from: { tag: V1, rows }, to: { tag: V2, table: BUDGET } };
    const r = await send(page, 'document:table-update', { changes: [change] });
    expect(r).toMatchObject({ updated: 1, unsaved: true });
    // What the user wrote in a table is not touched.
    expect(r.tables).toEqual([
      { tag: V2, rows: BUDGET_ROWS },
      { tag: V1, rows: by },
    ]);
    await type(page, ' two');
    await frame(page).evaluate(() => {
      (window as any).editor.Undo();
      (window as any).editor.Undo();
    });
    expect((await send(page, 'document:table-list')).tables).toEqual(before);
    await send(page, 'document:table-update', { changes: [change] });
    const saved = await save(page);
    expect(saved.text[0]).toBe('First one');
    expect(saved.text).toContain('Middle');
    expect(saved.text).toContain('Last');
    expect(saved.text).toContain('by hand');
    expect(saved.controls).toHaveLength(2);
  });

  test('the cursor inside a replaced table stays in the document', async ({ page }) => {
    const rows = [['Item'], ['Machine']];
    await open(page, toBase64(buildDocx('', paragraph(run('First')) + linked(V1, ...rows) + paragraph(run('Z')) + A4)));
    await cursor(page, 0, 8);
    const to = { tag: V2, table: { cells: [[{ text: 'New' }], [{ text: 'Row' }]] } };
    await send(page, 'document:table-update', { changes: [{ from: { tag: V1, rows }, to }] });
    await type(page, 'x');
    expect((await send(page, 'document:table-list')).tables).toEqual([{ tag: V2, rows: [['xNew'], ['Row']] }]);
    // Edited by hand since: the same change no longer applies. Unlinked, it is a plain table.
    const from = { tag: V2, rows: [['xNew'], ['Row']] };
    expect(
      (await send(page, 'document:table-update', { changes: [{ from: { ...from, rows: [['New'], ['Row']] }, to }] }))
        .updated,
    ).toBe(0);
    expect(await send(page, 'document:table-update', { changes: [{ from, to: null }] })).toMatchObject({
      updated: 1,
      tables: [],
    });
    const saved = await save(page);
    expect(saved.controls).toHaveLength(0);
    expect(saved.text).toEqual(['First', 'xNew', 'Row', 'Z']);
  });

  test('goes after the table or the paragraph of the cursor, never inside', async ({ page }) => {
    await open(page, toBase64(buildDocx('', wordTable(['a', 'b']) + paragraph(run('Last')) + A4)));
    await cursor(page, 0, 0);
    const table = { cells: [[{ text: 'one' }]] };
    await send(page, 'document:table-insert', { tag: V1, table });
    await cursor(page, 0, 0);
    await send(page, 'document:table-insert', {
      tag: V2,
      // Two merges in the same row.
      table: {
        cells: [[{ text: 'two' }, { text: '' }, { text: '2' }, { text: '' }]],
        merges: [
          { row: 0, column: 0, rows: 1, columns: 2 },
          { row: 0, column: 2, rows: 1, columns: 2 },
        ],
      },
    });
    // At the end of the text a paragraph is added to go on writing.
    await send(page, 'document:table-insert', { tag: V1, at: 'end', table: { cells: [[{ text: 'three' }]] } });
    await type(page, 'End');
    const saved = await save(page);
    expect(saved.text).toEqual(['a', 'b', 'two', '2', 'one', 'Last', 'three', 'End']);
    expect(saved.controls).toHaveLength(3);
    // Two tables side by side would become one in Word.
    expect(saved.xml).not.toMatch(/<\/w:sdt><w:sdt>|<\/w:tbl><w:tbl>/);
  });

  test('refuses invalid tables, unclear places and a read-only document', async ({ page }) => {
    await open(page, toBase64(buildDocx('', paragraph(run('Same')) + paragraph(run('Same')) + A4)));
    const table = { cells: [[{ text: 'one' }]] };
    const insert = (payload: Record<string, unknown>) =>
      refused(page, 'document:table-insert', { tag: V1, table, ...payload });
    expect(await insert({ tag: 'free text' })).toContain('Invalid table');
    expect(await insert({ table: { cells: [] } })).toContain('Invalid table');
    expect(await insert({ after: 'Same' })).toContain('more than once');
    expect(await insert({ after: 'Other' })).toContain('Text not found');
    await send(page, 'document:set-readonly', { readonly: true });
    expect(await insert({})).toContain('readonly');
    await send(page, 'document:set-readonly', { readonly: false });
    expect((await send(page, 'document:table-list')).tables).toEqual([]);
  });

  test('the Word menu and the Insert tab ask the host for a sheet', async ({ page }) => {
    await open(page, toBase64(buildDocx('', paragraph(run('First')) + A4)));
    const editor = page.frameLocator('#e').frameLocator('iframe[name="frameEditor"]');
    const asked = () => page.evaluate(() => heard.filter((x) => x === 'document:table-request').length);
    await editor.locator('#editor_sdk').click({ button: 'right', position: { x: 500, y: 300 } });
    await expect(editor.getByText('Inserisci dato…')).toBeVisible();
    await editor.getByText('Inserisci da un foglio…').click();
    await expect.poll(asked).toBe(1);
    await editor.locator('a[data-tab="ins"]').click();
    const button = editor.locator('#slot-btn-host-table button');
    await expect(button).toHaveText('Foglio');
    await expect(editor.locator('#slot-btn-host-field button')).toBeVisible();
    await button.click();
    await expect.poll(asked).toBe(2);
  });
});
