import { getDocmentObj } from '@ranuts/shared/store';
import { hostSaveOrigin } from '../../host-save';
import { getReadonlyMode } from '../readonly';
import { installHostInsertButton } from './host-insert-button';

/**
 * "Foglio" next to "Chart" in the Insert tab of Word, for a host that opened the
 * editor with `hostSave=1&hostTables=1`: it asks the host for a part of one of
 * its spreadsheets, exactly as the right-click item does (./host-context-menu).
 */
const ICON =
  'M4 5h20v18H4zM5 6v3h18V6zM5 10v3h5v-3zM11 10v3h6v-3zM18 10v3h5v-3zM5 14v3h5v-3zM11 14v3h6v-3zM18 14v3h5v-3zM5 18v4h5v-4zM11 18v4h6v-4zM18 18v4h5v-4z';

/** `hostTables=1` next to `hostSave=1`: the host has spreadsheets to offer. */
export const hostTablesEnabled = (): boolean =>
  Boolean(hostSaveOrigin()) && new URLSearchParams(window.location.search).get('hostTables') === '1';

export const hostTableButtonRequired = (): boolean =>
  hostTablesEnabled() && /\.docx$/i.test(getDocmentObj()?.fileName || '');

/** The host shows its own choice of file and cells and answers with document:table-insert. */
export function requestHostTable(): void {
  const origin = hostSaveOrigin();
  if (origin && !getReadonlyMode()) window.parent.postMessage({ type: 'document:table-request' }, origin);
}

export const installHostTableButton = (win: Window): boolean =>
  hostTableButtonRequired() &&
  installHostInsertButton(win, {
    name: 'table',
    caption: 'Foglio',
    hint: 'Inserisci da un foglio',
    icon: ICON,
    onClick: requestHostTable,
  });
