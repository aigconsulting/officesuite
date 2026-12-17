import { getEditorApi } from './agent-plugin/editor-bridge';
import { isDocumentContentReady, getDocumentOpenError } from './onlyoffice/open-state';
import { getReadonlyMode } from './onlyoffice/readonly';

const MAX_TEXT = 8000;
type SelectionApi = {
  pluginMethod_GetSelectionType?: () => unknown;
  pluginMethod_GetSelectedText?: () => unknown;
  asc_GetSelectedText?: (plain: boolean) => unknown;
  asc_PasteHtmlAsText?: (html: string, done: () => void, fail: () => void) => unknown;
  pluginMethod_InputText?: (text: string) => unknown;
  canEdit?: () => boolean;
};

export function readSelection(api: SelectionApi, format = 'DOCX'): string {
  if (typeof api.pluginMethod_GetSelectionType !== 'function' ||
      typeof api.pluginMethod_GetSelectedText !== 'function') {
    throw new Error('Selection API unavailable');
  }
  const type = api.pluginMethod_GetSelectionType();
  const slide = format.toUpperCase() === 'PPTX';
  if (!slide && type !== 'text') throw new Error('Select text first');
  const text = api.pluginMethod_GetSelectedText();
  // Slide selection bounds can have zero width. Require a second, plain
  // selection read before accepting a non-text classification.
  if (type !== 'text' && (typeof api.asc_GetSelectedText !== 'function' ||
      api.asc_GetSelectedText(true) !== text)) throw new Error('Select text first');
  if (typeof text !== 'string' || !text.trim() || text.length > MAX_TEXT) {
    throw new Error('Selection empty or too large');
  }
  return text.replace(/\r\n?/g, '\n');
}

export function replaceSelection(api: SelectionApi, expected: unknown, replacement: unknown, format = 'DOCX'): Promise<void> {
  if (typeof expected !== 'string' || typeof replacement !== 'string' ||
      !expected.trim() || !replacement.trim() || expected.length > MAX_TEXT ||
      replacement.length > MAX_TEXT || /[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(replacement)) {
    throw new Error('Invalid replacement');
  }
  const paste = api.asc_PasteHtmlAsText;
  if (api.canEdit?.() === false) throw new Error('Replacement unavailable');
  if (readSelection(api, format) !== expected) throw new Error('Selection changed; select and review again');
  // Double-clicking a word may select its following separator too.
  const before = expected.match(/^[ \u00a0]+/)?.[0] ?? '';
  const after = expected.match(/[ \u00a0]+$/)?.[0] ?? '';
  const text = (before && !/^\s/.test(replacement) ? before : '') + replacement +
    (after && !/\s$/.test(replacement) ? after : '');
  if (text.length > MAX_TEXT) throw new Error('Invalid replacement');
  // Some WASM packages expose only the literal keyboard input method.
  // Never send a second command after a failed or uncertain dispatch.
  if (typeof paste !== 'function') {
    if (typeof api.pluginMethod_InputText !== 'function') throw new Error('Replacement unavailable');
    if (/[\r\n\t]/.test(replacement)) throw new Error('In questo editor seleziona una sola riga e proponi testo senza a capo o tabulazioni.');
    if (api.pluginMethod_InputText(text) === false) throw new Error('Replacement refused');
    return Promise.resolve();
  }
  // The SDK exposes this text insertion entry point in both editors.
  // Only fixed line breaks are markup. Never pass model HTML to the SDK.
  const literal = text.replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/\r\n?|\n/g, '<br>');
  return new Promise<void>((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('Check the editor before retrying')), 7000);
    const done = () => { clearTimeout(timer); resolve(); };
    const fail = () => { clearTimeout(timer); reject(new Error('Replacement refused')); };
    try {
      if (paste.call(api, '<span>' + literal + '</span>', done, fail) === false) fail();
    } catch { fail(); }
  });
}

export function requireHostSelectionApi(format: string): SelectionApi {
  if (!['DOCX', 'PPTX'].includes(format.toUpperCase())) throw new Error('Unsupported editor format');
  if (!isDocumentContentReady() || getDocumentOpenError() || getReadonlyMode()) {
    throw new Error('Editor unavailable or readonly');
  }
  const api = getEditorApi();
  if (!api) throw new Error('Editor not ready');
  return api;
}
