/**
 * A button of the host page next to "Chart" in the Insert tab of Word, shared by
 * the Gantt and the project data (./host-gantt-button, ./host-field-button).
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

export type HostInsertButton = {
  /** Names the slot (`slot-btn-host-<name>`) and the icon class. */
  name: string;
  caption: string;
  hint: string;
  /** The `d` of a 28 x 28 icon, drawn in the colour of the toolbar. */
  icon: string;
  onClick: () => void;
};

export function installHostInsertButton(
  win: Window,
  { name, caption, hint, icon, onClick }: HostInsertButton,
): boolean {
  const doc = win.document;
  const id = `slot-btn-host-${name}`;
  if (doc.getElementById(id)) return true;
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

  const mask =
    "url(\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 28 28'%3E" +
    `%3Cpath fill-rule='evenodd' d='${icon}'/%3E%3C/svg%3E")`;
  const style = doc.createElement('style');
  style.textContent =
    `#${id} .icon.host-${name}{background:var(--icon-normal,#444);` +
    `-webkit-mask:${mask} center/contain no-repeat;mask:${mask} center/contain no-repeat}`;
  doc.head.appendChild(style);
  const slot = doc.createElement('span');
  slot.id = id;
  slot.className = chartSlot.className;
  chartSlot.after(slot);
  const button = new Button({
    cls: 'btn-toolbar x-huge icon-top',
    iconCls: `toolbar__icon host-${name}`,
    caption,
    dataHint: '1',
    dataHintDirection: 'bottom',
    dataHintOffset: 'small',
  });
  button.render(frame.$(slot));
  button.updateHint?.(hint);
  button.on('click', onClick);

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
