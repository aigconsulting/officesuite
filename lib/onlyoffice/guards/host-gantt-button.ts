import { getDocmentObj } from '@ranuts/shared/store';
import { hostSaveOrigin } from '../../host-save';
import { getReadonlyMode } from '../readonly';

/**
 * "Gantt" next to "Chart" in the Insert tab of Word, for a host that opened the
 * editor with `hostSave=1&hostGantt=1`. It asks the host for a chart exactly as
 * the right-click item does (./host-context-menu).
 *
 * Internal, version-specific seams of documenteditor/main/app.js: the Toolbar
 * controller, its `toolbar` view, `btnInsertChart`, `lockToolbar` (called at
 * every change of the selection) and `processPanelVisible` (moves what does not
 * fit under "More"). When one is missing the button is not added.
 */
type Button = {
  cmpEl?: { closest: (selector: string) => ArrayLike<HTMLElement> };
  render: (slot: unknown) => void;
  on: (event: string, handler: () => void) => unknown;
  updateHint?: (hint: string) => void;
  setDisabled: (disabled: boolean) => void;
  isDisabled: () => boolean;
};
type ToolbarView = {
  btnInsertChart?: Button;
  lockToolbar?: (...args: unknown[]) => unknown;
  processPanelVisible?: (panel: null, now: boolean) => void;
};
type Frame = {
  $?: (element: HTMLElement) => unknown;
  DE?: { getController: (name: string) => { toolbar?: ToolbarView; _state?: { in_chart?: boolean } } };
  Common?: { UI?: { Button?: new (options: Record<string, unknown>) => Button } };
};

const SLOT_ID = 'slot-btn-host-gantt';
const ICON =
  "url(\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 28 28'%3E" +
  "%3Cpath fill-rule='evenodd' d='M4 4h1v19h19v1H4zM7 5h10v4H7zM8 6v2h8V6zM11 11h10v4H11zM12 12v2h8v-2zM16 17h8v4h-8zM17 18v2h6v-2z'/%3E%3C/svg%3E\")";
const CSS =
  `#${SLOT_ID} .icon.host-gantt{background:var(--icon-normal,#444);` +
  `-webkit-mask:${ICON} center/contain no-repeat;mask:${ICON} center/contain no-repeat}`;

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

export function installHostGanttButton(win: Window): boolean {
  if (!hostGanttButtonRequired()) return false;
  const doc = win.document;
  if (doc.getElementById(SLOT_ID)) return true;
  const frame = win as unknown as Frame;
  let controller;
  try {
    controller = frame.DE?.getController('Toolbar');
  } catch {
    return false;
  }
  const toolbar = controller?.toolbar;
  const chart = toolbar?.btnInsertChart;
  const chartSlot = chart?.cmpEl?.closest('.btn-slot')[0];
  const Button = frame.Common?.UI?.Button;
  if (!toolbar || !chart || !chartSlot || !Button || !frame.$ || typeof toolbar.lockToolbar !== 'function')
    return false;

  const style = doc.createElement('style');
  style.textContent = CSS;
  doc.head.appendChild(style);
  const slot = doc.createElement('span');
  slot.id = SLOT_ID;
  slot.className = chartSlot.className;
  chartSlot.after(slot);
  const button = new Button({
    cls: 'btn-toolbar x-huge icon-top',
    iconCls: 'toolbar__icon host-gantt',
    caption: 'Gantt',
    dataHint: '1',
    dataHintDirection: 'bottom',
    dataHintOffset: 'small',
  });
  button.render(frame.$(slot));
  button.updateHint?.('Inserisci Gantt');
  button.on('click', requestHostGantt);

  // Available where a chart can be inserted. With a chart selected the vendor
  // button stays on to change that chart, which is of no use here.
  const sync = (): void => {
    const disabled = chart.isDisabled() || Boolean(controller?._state?.in_chart);
    if (button.isDisabled() !== disabled) button.setDisabled(disabled);
  };
  const lock = toolbar.lockToolbar;
  toolbar.lockToolbar = function (this: ToolbarView, ...args: unknown[]) {
    const result = lock.apply(this, args);
    sync();
    return result;
  };
  sync();
  toolbar.processPanelVisible?.(null, true);
  return true;
}
