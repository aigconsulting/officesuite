import { describe, expect, it, vi } from 'vitest';
import { readSelection, replaceSelection } from '../../lib/host-selection';

describe('host selection adapter', () => {
  function api(text = 'Testo originale') {
    return {
      pluginMethod_GetSelectionType: () => 'text',
      pluginMethod_GetSelectedText: () => text,
      pluginMethod_ReplaceTextSmart: vi.fn(),
    };
  }
  it('reads bounded text and dispatches a literal replacement', () => {
    const editor = api();
    expect(readSelection(editor)).toBe('Testo originale');
    replaceSelection(editor, 'Testo originale', 'Nuovo testo\nSeconda riga');
    expect(editor.pluginMethod_ReplaceTextSmart).toHaveBeenCalledWith(['Nuovo testo', 'Seconda riga']);
  });
  it('rejects stale selections, empty or oversized content and unavailable methods', () => {
    const editor = api();
    expect(() => replaceSelection(editor, 'Altro testo', 'Nuovo')).toThrow();
    expect(() => replaceSelection(editor, 'Testo originale', 'x'.repeat(8001))).toThrow();
    expect(() => readSelection(api(''))).toThrow();
    expect(() => readSelection({})).toThrow();
    expect(editor.pluginMethod_ReplaceTextSmart).not.toHaveBeenCalled();
  });
});
