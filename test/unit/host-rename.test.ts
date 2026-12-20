import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanTitle, hostRenameEnabled, onRenameRequest, requestRename, setEditorTitle } from '../../lib/host-rename';

afterEach(() => {
  vi.restoreAllMocks();
  window.history.replaceState({}, '', '/');
});

describe('host-managed renaming', () => {
  it('stays off unless the host opted in with hostSave and hostRename', () => {
    vi.spyOn(window, 'parent', 'get').mockReturnValue({ postMessage: vi.fn() } as unknown as Window);
    window.history.replaceState({}, '', '/?hostSave=1&embedOrigin=https://example.com');
    expect(hostRenameEnabled()).toBe(false);
    window.history.replaceState({}, '', '/?hostSave=1&embedOrigin=https://example.com&hostRename=1');
    expect(hostRenameEnabled()).toBe(true);
    window.history.replaceState({}, '', '/?hostRename=1');
    expect(hostRenameEnabled()).toBe(false);
  });

  it('cleans the name: one line, no extension, at most 200 characters', () => {
    expect(cleanTitle('  Relazione tecnica.docx ', 'docx')).toBe('Relazione tecnica');
    expect(cleanTitle('Budget.XLSX', 'xlsx')).toBe('Budget');
    expect(cleanTitle('Riga\nnuova', 'docx')).toBe('Riga nuova');
    expect(cleanTitle('x'.repeat(250), 'docx')).toHaveLength(200);
    expect(cleanTitle('   ', 'docx')).toBeNull();
    expect(cleanTitle(42, 'docx')).toBeNull();
  });

  it('forwards the vendor rename request and shows the confirmed title', () => {
    const seen: string[] = [];
    const stop = onRenameRequest((title) => seen.push(title));
    requestRename({ data: 'Nuovo nome.pptx' }, 'pptx');
    requestRename({ data: '' }, 'pptx');
    stop();
    requestRename({ data: 'Dopo' }, 'pptx');
    expect(seen).toEqual(['Nuovo nome']);
    const setMetaData = vi.fn();
    expect(setEditorTitle({ setMetaData }, 'Nuovo nome', 'pptx')).toBe(true);
    expect(setMetaData).toHaveBeenCalledWith({ title: 'Nuovo nome.pptx' });
    expect(setEditorTitle({}, 'Nuovo nome', 'pptx')).toBe(false);
    expect(setEditorTitle({ setMetaData }, ' ', 'pptx')).toBe(false);
  });
});
