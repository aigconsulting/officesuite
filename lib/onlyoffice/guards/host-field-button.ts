import { getDocmentObj } from '@ranuts/shared/store';
import { hostSaveOrigin } from '../../host-save';
import { getReadonlyMode } from '../readonly';
import { installHostInsertButton } from './host-insert-button';

/**
 * "Dato" next to "Chart" in the Insert tab of Word, for a host that opened the
 * editor with `hostSave=1&hostFields=1`: it asks the host for one of its data,
 * exactly as the right-click item does (./host-context-menu).
 */
const ICON = 'M9 4H6v20h3v1H5V3h4zM19 3h4v22h-4v-1h3V4h-3zM9 9h10v1H9zM9 13.5h10v1H9zM9 18h6v1H9z';

/** `hostFields=1` next to `hostSave=1`: the host has data to offer. */
export const hostFieldsEnabled = (): boolean =>
  Boolean(hostSaveOrigin()) && new URLSearchParams(window.location.search).get('hostFields') === '1';

export const hostFieldButtonRequired = (): boolean =>
  hostFieldsEnabled() && /\.docx$/i.test(getDocmentObj()?.fileName || '');

/** The host shows its own list of data and answers with document:field-insert. */
export function requestHostField(): void {
  const origin = hostSaveOrigin();
  if (origin && !getReadonlyMode()) window.parent.postMessage({ type: 'document:field-request' }, origin);
}

export const installHostFieldButton = (win: Window): boolean =>
  hostFieldButtonRequired() &&
  installHostInsertButton(win, {
    name: 'field',
    caption: 'Dato',
    hint: 'Inserisci dato',
    icon: ICON,
    onClick: requestHostField,
  });
