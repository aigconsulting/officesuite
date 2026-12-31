import { getDocmentObj } from '@ranuts/shared/store';
import { hostSaveOrigin } from '../../host-save';
import { getReadonlyMode } from '../readonly';
import { installHostInsertButton } from './host-insert-button';

/**
 * "Gantt" next to "Chart" in the Insert tab of Word, for a host that opened the
 * editor with `hostSave=1&hostGantt=1`. It asks the host for a chart exactly as
 * the right-click item does (./host-context-menu).
 */
const ICON = 'M4 4h1v19h19v1H4zM7 5h10v4H7zM8 6v2h8V6zM11 11h10v4H11zM12 12v2h8v-2zM16 17h8v4h-8zM17 18v2h6v-2z';

/** `hostGantt=1` next to `hostSave=1`: the host has Gantt charts to offer. */
export const hostGanttEnabled = (): boolean =>
  Boolean(hostSaveOrigin()) && new URLSearchParams(window.location.search).get('hostGantt') === '1';

export const hostGanttButtonRequired = (): boolean =>
  hostGanttEnabled() && /\.docx$/i.test(getDocmentObj()?.fileName || '');

/** The host shows its own list of charts and answers with document:picture-insert at the cursor. */
export function requestHostGantt(): void {
  const origin = hostSaveOrigin();
  if (origin && !getReadonlyMode()) window.parent.postMessage({ type: 'document:gantt-request' }, origin);
}

export const installHostGanttButton = (win: Window): boolean =>
  hostGanttButtonRequired() &&
  installHostInsertButton(win, {
    name: 'gantt',
    caption: 'Gantt',
    hint: 'Inserisci Gantt',
    icon: ICON,
    onClick: requestHostGantt,
  });
