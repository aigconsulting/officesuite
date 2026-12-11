import { getEditorApi } from './agent-plugin/editor-bridge';
import { isDocumentContentReady, getDocumentOpenError } from './onlyoffice/open-state';
import { getReadonlyMode } from './onlyoffice/readonly';

const MAX_TEXT = 8000;
type SelectionApi = {
  pluginMethod_GetSelectionType?: () => unknown;
  pluginMethod_GetSelectedText?: () => unknown;
  pluginMethod_ReplaceTextSmart?: (lines: string[]) => unknown;
};

export function readSelection(api: SelectionApi): string {
  if (typeof api.pluginMethod_GetSelectionType !== 'function' ||
      typeof api.pluginMethod_GetSelectedText !== 'function') {
    throw new Error('Selection API unavailable');
  }
  if (api.pluginMethod_GetSelectionType() !== 'text') throw new Error('Select text first');
  const text = api.pluginMethod_GetSelectedText();
  if (typeof text !== 'string' || !text.trim() || text.length > MAX_TEXT) {
    throw new Error('Selection empty or too large');
  }
  return text.replace(/\r\n?/g, '\n');
}

export function replaceSelection(api: SelectionApi, expected: unknown, replacement: unknown): void {
  if (typeof expected !== 'string' || typeof replacement !== 'string' ||
      !expected.trim() || !replacement.trim() || expected.length > MAX_TEXT ||
      replacement.length > MAX_TEXT || /[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(replacement)) {
    throw new Error('Invalid replacement');
  }
  if (typeof api.pluginMethod_ReplaceTextSmart !== 'function') throw new Error('Replacement unavailable');
  if (readSelection(api) !== expected) throw new Error('Selection changed; select and review again');
  api.pluginMethod_ReplaceTextSmart(replacement.split(/\r\n|\r|\n/));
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
