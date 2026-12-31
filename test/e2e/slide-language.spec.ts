import type { Page } from '@playwright/test';
import { buildPptx, toBase64 } from './lib/ooxml';
import { expect, test } from './lib/l0';

declare function post(type: string, payload?: Record<string, unknown>): Promise<any>;

/**
 * With no text selected the slide editor said "English - United States"
 * whatever the file said (see lib/onlyoffice/guards/slide-language.ts).
 */
const statusLanguage = async (page: Page) =>
  page
    .frames()
    .find((f) => /presentationeditor/.test(f.url()))
    ?.evaluate(() => document.querySelector<HTMLElement>('#btn-cnt-lang, .cnt-lang')?.innerText.trim() ?? '')
    .catch(() => '');

test.describe('language of a presentation in the status bar', () => {
  test.describe.configure({ timeout: 120_000 });

  for (const [lang, label] of [
    ['it-IT', /^Italiano/],
    [undefined, /^English/],
  ] as const) {
    test(`a file ${lang ? `in ${lang}` : 'with no language'}`, async ({ page }) => {
      await page.goto('/embed-demo.html');
      await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
      await page.evaluate(
        async (b64) => {
          const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
          await post('document:open-buffer', { fileName: 'lang.pptx', buffer: bytes.buffer, readonly: false });
        },
        toBase64(buildPptx('Titolo', { lang })),
      );
      await expect.poll(() => statusLanguage(page), { timeout: 60_000 }).toMatch(label);
    });
  }
});
