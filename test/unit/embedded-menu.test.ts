import { afterEach, describe, expect, it, vi } from 'vitest';
import { injectLocalChromeCss } from '../../lib/onlyoffice/guards/chrome';

const injectedCss = (): string => {
  const doc = document.implementation.createHTMLDocument('editor');
  injectLocalChromeCss(doc);
  injectLocalChromeCss(doc);
  const styles = doc.querySelectorAll('#oo-local-chrome-css');
  expect(styles).toHaveLength(1);
  return styles[0].textContent || '';
};

afterEach(() => vi.restoreAllMocks());

describe('menu colour of the embedded editor', () => {
  it('is white for Word, Excel and PowerPoint inside a host page', () => {
    vi.spyOn(window, 'parent', 'get').mockReturnValue({} as Window);
    const css = injectedCss();
    for (const app of ['document', 'spreadsheet', 'presentation']) {
      expect(css).toContain(`--toolbar-header-${app}: #fff`);
    }
    // Only the white theme: a dark theme picked inside the editor stays dark.
    expect(css.match(/#toolbar/g)).toHaveLength(1);
    expect(css).toContain(':root .theme-white.theme-white #toolbar');
  });

  it('keeps the theme of the editor opened on its own', () => {
    const css = injectedCss();
    expect(css).toContain('.btn-current-user');
    expect(css).not.toContain('theme-white');
  });
});
