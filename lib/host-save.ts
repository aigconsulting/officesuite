// Opt-in host save protocol; no changes to standalone or legacy embeds.
export function hostSaveOrigin(): string | null {
  if (typeof window === 'undefined' || window.parent === window) return null;
  const params = new URLSearchParams(window.location.search);
  if (params.get('hostSave') !== '1') return null;
  const origin = params.get('embedOrigin');
  try {
    const url = new URL(origin || '');
    return url.origin === origin && url.protocol === 'https:' ? origin : null;
  } catch {
    return null;
  }
}

export function requestHostSave(): boolean {
  const origin = hostSaveOrigin();
  if (!origin) return false;
  window.parent.postMessage({ type: 'document:save-request' }, origin);
  return true;
}
