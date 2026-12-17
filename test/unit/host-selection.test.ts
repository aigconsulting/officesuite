import { describe, expect, it, vi } from 'vitest';
import { readSelection, replaceSelection } from '../../lib/host-selection';

describe('host selection adapter', () => {
  function api(text = 'Testo originale') {
    return {
      pluginMethod_GetSelectionType: () => 'text',
      pluginMethod_GetSelectedText: () => text,
      asc_PasteHtmlAsText: vi.fn((_html: string, done: () => void) => done()),
    };
  }
  it('reads bounded text and dispatches a literal replacement', async () => {
    const editor = api();
    expect(readSelection(editor)).toBe('Testo originale');
    await replaceSelection(editor, 'Testo originale', '<Nuovo> & testo\nSeconda riga');
    expect(editor.asc_PasteHtmlAsText).toHaveBeenCalledWith('<span>&lt;Nuovo&gt; &amp; testo<br>Seconda riga</span>', expect.any(Function), expect.any(Function));
  });
  it('requires matching plain text on slides with ambiguous geometry', async () => {
    const editor = { ...api(), pluginMethod_GetSelectionType: () => 'drawing', asc_GetSelectedText: () => 'Testo originale' };
    expect(() => readSelection(editor)).toThrow();
    expect(readSelection(editor, 'pptx')).toBe('Testo originale');
    expect(() => readSelection({ ...editor, asc_GetSelectedText: () => null }, 'pptx')).toThrow();
    expect(() => replaceSelection({ ...editor, canEdit: () => false }, 'Testo originale', 'Altro', 'pptx')).toThrow();
    expect(editor.asc_PasteHtmlAsText).not.toHaveBeenCalled();
    await replaceSelection(editor, 'Testo originale', 'Altro', 'pptx');
    expect(editor.asc_PasteHtmlAsText).toHaveBeenCalledWith('<span>Altro</span>', expect.any(Function), expect.any(Function));
  });
  it('uses literal input only for single lines on WASM builds without the paste API', async () => {
    const input = vi.fn();
    const editor = { ...api(), asc_PasteHtmlAsText: undefined, pluginMethod_InputText: input };
    expect(() => replaceSelection(editor, 'stale', 'Nuovo')).toThrow();
    expect(() => replaceSelection(editor, 'Testo originale', 'Uno\nDue')).toThrow();
    expect(() => replaceSelection({ ...editor, canEdit: () => false }, 'Testo originale', 'x')).toThrow();
    expect(input).not.toHaveBeenCalled();
    await replaceSelection(editor, 'Testo originale', '<A> & B');
    expect(input).toHaveBeenCalledExactlyOnceWith('<A> & B');
  });
  it('preserves selected word separators exactly once', async () => {
    const input = vi.fn();
    const editor = { ...api('Modificare '), asc_PasteHtmlAsText: undefined, pluginMethod_InputText: input };
    await replaceSelection(editor, 'Modificare ', 'Verificato', 'PPTX');
    await replaceSelection(editor, 'Modificare ', 'Verificato ', 'PPTX');
    expect(input.mock.calls).toEqual([['Verificato '], ['Verificato ']]);
  });
  it('reports rejection without retrying', async () => {
    const editor = { ...api(), asc_PasteHtmlAsText: vi.fn(() => false) };
    await expect(replaceSelection(editor, 'Testo originale', 'Altro')).rejects.toThrow();
    expect(editor.asc_PasteHtmlAsText).toHaveBeenCalledTimes(1);
  });
  it('rejects stale selections, empty or oversized content and unavailable methods', () => {
    const editor = api();
    expect(() => replaceSelection(editor, 'Altro testo', 'Nuovo')).toThrow();
    expect(() => replaceSelection(editor, 'Testo originale', 'x'.repeat(8001))).toThrow();
    expect(() => readSelection(api(''))).toThrow();
    expect(() => readSelection({})).toThrow();
    expect(editor.asc_PasteHtmlAsText).not.toHaveBeenCalled();
  });
});
