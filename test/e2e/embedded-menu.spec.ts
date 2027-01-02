import { buildDocx, buildPptx, buildXlsx, toBase64 } from './lib/ooxml';
import { expect, test } from './lib/l0';

declare function post(type: string, payload?: Record<string, unknown>): Promise<any>;

/**
 * Inside a host page the menu is one white surface, while the ground around
 * the page keeps the theme's grey. Read from the computed styles of the real
 * editor: the vendor's stylesheet can load after ours, so only the cascade in
 * a real frame says which rule wins.
 */
const WHITE = 'rgb(255, 255, 255)';

test.describe('menu of the embedded editor (real editor)', () => {
  test.describe.configure({ timeout: 120_000 });

  for (const [kind, build] of [
    ['docx', () => buildDocx('menu')],
    ['xlsx', () => buildXlsx({ rows: [[1]] })],
    ['pptx', () => buildPptx('menu')],
  ] as const) {
    test(`${kind}: tabs and command bar are white, the ground stays grey`, async ({ page }) => {
      await page.goto('/embed-demo.html');
      await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
      await page.evaluate(
        async ({ b64, fileName }) => {
          const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
          await post('document:open-buffer', { fileName, buffer: bytes.buffer, readonly: false });
        },
        { b64: toBase64(build()), fileName: `menu.${kind}` },
      );
      const colours = () =>
        page
          .frames()
          .find((f) => /editor\/main\/index/.test(f.url()))
          ?.evaluate(() => {
            const of = (selector: string) => {
              const el = document.querySelector(selector);
              return el ? getComputedStyle(el).backgroundColor : '';
            };
            const ground = getComputedStyle(document.body).getPropertyValue('--canvas-background').trim();
            return { tabs: of('#toolbar .tabs'), commands: of('#toolbar .box-controls'), ground };
          })
          .catch(() => undefined);
      await expect.poll(colours, { timeout: 60_000 }).toEqual({ tabs: WHITE, commands: WHITE, ground: '#f3f3f3' });
    });
  }
});
