import { describe, expect, it, vi } from 'vitest';
import { readSelection, replaceSelection } from '../../lib/host-selection';

vi.mock('../../lib/agent-plugin/editor-bridge', () => ({ editorTextFormat: () => 1, getEditorApi: vi.fn() }));

describe('host selection adapter', () => {
  function api(text = 'Testo originale') {
    return {
      pluginMethod_GetSelectionType: () => 'text',
      pluginMethod_GetSelectedText: () => text,
      asc_PasteData: vi.fn(),
    };
  }
  it('reads bounded text and dispatches a literal replacement', () => {
    const editor = api();
    expect(readSelection(editor)).toBe('Testo originale');
    replaceSelection(editor, 'Testo originale', 'Nuovo testo\nSeconda riga');
    expect(editor.asc_PasteData).toHaveBeenCalledWith(1, 'Nuovo testo\nSeconda riga');
  });
  it('requires matching plain text on slides with ambiguous geometry', () => {
    const editor = { ...api(), pluginMethod_GetSelectionType: () => 'drawing', asc_GetSelectedText: () => 'Testo originale' };
    expect(() => readSelection(editor)).toThrow();
    expect(readSelection(editor, 'pptx')).toBe('Testo originale');
    expect(() => readSelection({ ...editor, asc_GetSelectedText: () => null }, 'pptx')).toThrow();
    expect(() => replaceSelection({ ...editor, canEdit: () => false }, 'Testo originale', 'Altro', 'pptx')).toThrow();
    expect(editor.asc_PasteData).not.toHaveBeenCalled();
    replaceSelection(editor, 'Testo originale', 'Altro', 'pptx');
    expect(editor.asc_PasteData).toHaveBeenCalledWith(1, 'Altro');
  });
  it('rejects stale selections, empty or oversized content and unavailable methods', () => {
    const editor = api();
    expect(() => replaceSelection(editor, 'Altro testo', 'Nuovo')).toThrow();
    expect(() => replaceSelection(editor, 'Testo originale', 'x'.repeat(8001))).toThrow();
    expect(() => readSelection(api(''))).toThrow();
    expect(() => readSelection({})).toThrow();
    expect(editor.asc_PasteData).not.toHaveBeenCalled();
  });
});
