import { isEmbeddedEditor } from '../ui-theme';
import { COMPACT_VIEWPORT_MAX_WIDTH } from '../viewport';

/**
 * Inside a host page the menu continues the host's white header: the tabs and
 * the command bar are one white surface closed by a hairline, instead of a
 * grey band with a rounded white card. The ground around the page, the rulers
 * and the side bars keep the theme's grey. Scoped to `theme-white`, the one an
 * embedded editor starts with, so a dark theme picked inside it is untouched;
 * the class is doubled to win over the vendor's own `:root .theme-white` rules,
 * whose stylesheet may load after this one.
 */
const EMBEDDED_WHITE_MENU_CSS = [
  ':root .theme-white.theme-white {',
  '  --toolbar-header-document: #fff; --toolbar-header-spreadsheet: #fff;',
  '  --toolbar-header-presentation: #fff; --toolbar-header-pdf: #fff;',
  '  --border-radius-toolbar: 0; --shadow-toolbar: none;',
  '}',
  ':root .theme-white.theme-white #toolbar { background-color: #fff; box-shadow: 0 1px #e3e8ee; }',
];

/**
 * Strip the OnlyOffice chrome that has no place in a single-user local editor
 * -- the current-user / co-users widgets, which describe a collaboration
 * session this build cannot have -- and hide the right panel on phone-sized
 * viewports. There is no DocEditor config switch for either in this build.
 * Embedded in a host page, the menu also turns white (see above).
 *
 * The header logo is deliberately NOT in that list. This site is a derivative
 * work of ONLYOFFICE, whose AGPL-3.0 headers add, under Section 7(b), the term
 * that the original product logo must be retained when the program is
 * distributed. It used to be hidden here (and the About pane switched off in
 * the DocEditor config) which left no product mark anywhere in the interface.
 * Both are back on purpose; do not "clean up" the header again.
 */
export function injectLocalChromeCss(doc: Document): void {
  if (!doc.getElementById('oo-local-chrome-css')) {
    const style = doc.createElement('style');
    style.id = 'oo-local-chrome-css';
    // The compact rule is a media query on purpose: it re-evaluates itself
    // on rotation and on every window resize, so the panel a phone cannot
    // afford stays gone no matter which orientation the document was
    // opened in. The JS side (syncCompactLayout) only handles what CSS
    // cannot: the thumbnails panel and the SDK's own canvas geometry.
    style.textContent = [
      '.btn-current-user, #tlb-box-users { display: none !important; }',
      `@media (max-width: ${COMPACT_VIEWPORT_MAX_WIDTH}px), (pointer: coarse) and (max-height: ${COMPACT_VIEWPORT_MAX_WIDTH}px) {`,
      '  [data-layout-name="rightMenu"] { display: none !important; }',
      '}',
      ...(isEmbeddedEditor() ? EMBEDDED_WHITE_MENU_CSS : []),
    ].join('\n');
    (doc.head || doc.documentElement).appendChild(style);
  }
}
