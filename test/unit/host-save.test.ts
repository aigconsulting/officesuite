import { afterEach, describe, expect, it, vi } from 'vitest';
import { hostSaveOrigin, requestHostSave } from '../../lib/host-save';

afterEach(() => {
  vi.restoreAllMocks();
  window.history.replaceState({}, '', '/');
});

describe('opt-in native host save', () => {
  it('does not redirect standalone saves', () => {
    window.history.replaceState({}, '', '/?hostSave=1&embedOrigin=https://example.com');
    expect(requestHostSave()).toBe(false);
  });

  it('posts only to the explicitly configured parent origin', () => {
    const postMessage = vi.fn();
    vi.spyOn(window, 'parent', 'get').mockReturnValue({ postMessage } as unknown as Window);
    window.history.replaceState({}, '', '/?hostSave=1&embedOrigin=https://example.com');
    expect(hostSaveOrigin()).toBe('https://example.com');
    expect(requestHostSave()).toBe(true);
    expect(postMessage).toHaveBeenCalledWith({ type: 'document:save-request' }, 'https://example.com');
    window.history.replaceState({}, '', '/?hostSave=1&embedOrigin=*');
    expect(requestHostSave()).toBe(false);
  });
});
