import { isDocumentContentReady, getDocumentOpenError } from './onlyoffice/open-state';
import { getReadonlyMode } from './onlyoffice/readonly';
import { editorFrame } from './host-saved-state';
import type { EditHistory } from './host-saved-state';

/**
 * Tables of a Word document owned by the host page, such as a part of a
 * spreadsheet: the host inserts them once and later replaces them by their tag.
 * Each one is a block content control whose tag is `<key>:<version>` and whose
 * content is a native table, so the user can read, print and style it.
 *
 * The user can type inside a table. The host reads tag and texts of every table
 * and names both in a change, so a table changed in the meantime is left alone.
 *
 * The SDK methods below are internal; they were checked in the real editor
 * (test/e2e/host-table.spec.ts).
 */

const TAG = /^[a-z]+:[A-Za-z0-9-]{1,40}:[a-f0-9]{8}:[a-f0-9]{8}$/;
const MAX_ROWS = 100;
const MAX_COLUMNS = 10;
const MAX_TEXT = 1000;
const MAX_CHANGES = 200;
const MAIN_TEXT = 0; // docpostype_Content

type Paragraph = {
  GetText?: () => string;
  MoveCursorToStartPos: () => void;
  Document_SetThisElementCurrent: (update: boolean) => void;
};
type Element = {
  GetAllParagraphs?: (options?: unknown) => Paragraph[];
  GetText?: () => string;
  IsEmpty?: () => boolean;
  IsTable?: () => boolean;
  IsParagraph?: () => boolean;
};
type Content = {
  Content: Element[];
  Internal_Content_Add: (position: number, element: unknown) => void;
  Internal_Content_Remove: (position: number, count: number) => void;
};
type Table = Element & { Content: Array<{ Content: Array<{ Content: Content }> }> };
type Control = {
  GetId: () => string;
  GetTag: () => string | undefined;
  SetTag: (tag: string) => void;
  SetAlias: (alias: string) => void;
  IsBlockLevel: () => boolean;
  Content: Content;
};
type LogicDocument = Content & {
  CurPos: { ContentPos: number };
  GetDocPosType: () => number;
  GetAllContentControls: () => Control[];
  GetContentControl: () => Control | null;
  RemoveContentControlWrapper: (id: string) => void;
  RemoveSelection: () => void;
  StartAction: (description: number) => void;
  FinalizeAction: () => void;
  Recalculate: () => void;
  UpdateInterface: () => void;
  UpdateSelection: () => void;
};
type BuilderRun = { SetBold: (on: boolean) => void; SetFontSize: (halfPoints: number) => void };
type BuilderParagraph = {
  AddText: (text: string) => BuilderRun;
  SetJc: (side: string) => void;
  SetSpacingBefore: (twips: number) => void;
  SetSpacingAfter: (twips: number) => void;
  SetFontSize: (halfPoints: number) => void;
  Paragraph: unknown;
};
type BuilderCell = {
  GetContent: () => {
    GetElement: (position: number) => BuilderParagraph;
    GetElementsCount: () => number;
    RemoveElement: (position: number) => void;
  };
  SetWidth: (type: string, value: number) => void;
  SetShd: (type: string, r: number, g: number, b: number, auto: boolean) => void;
};
type BuilderRow = {
  GetCell: (column: number) => BuilderCell;
  SetTableHeader: (on: boolean) => void;
  SetCantSplit: (on: boolean) => void;
};
type BuilderTable = {
  Table: unknown;
  GetRow: (row: number) => BuilderRow;
  MergeCells: (cells: BuilderCell[]) => BuilderCell | null;
  SetWidth: (type: string, value: number) => void;
} & Record<`SetTableCellMargin${'Top' | 'Bottom' | 'Left' | 'Right'}`, (twips: number) => void> &
  Record<
    `SetTableBorder${'Top' | 'Bottom' | 'Left' | 'Right' | 'InsideH' | 'InsideV'}`,
    (type: string, size: number, space: number, r: number, g: number, b: number) => void
  >;
type Builder = {
  CreateTable: (columns: number, rows: number) => BuilderTable;
  CreateParagraph: () => { Paragraph: unknown };
  CreateBlockLvlSdt: () => { Sdt: Control };
};
export type TableApi = {
  canEdit?: () => unknown;
  WordControl?: { m_oLogicDocument?: LogicDocument };
};
export type TableContext = { api: TableApi; builder: Builder; history?: EditHistory };

type Cell = { text: string; right?: boolean; bold?: boolean };
type Merge = { row: number; column: number; rows: number; columns: number };
/** A full grid: the cells covered by a merge are there, empty. */
export type TableContent = {
  cells: Cell[][];
  merges?: Merge[];
  /** Rows repeated at the top of each page, in bold on `fill`. */
  headerRows?: number;
  /** Share of the page width of each column, in percent. */
  widths?: number[];
  /** Half-points; the font is always the one of the document. */
  size?: number;
  fill?: string;
  border?: string;
};
/** `rows`: the text of each cell; a cell merged across columns is one, across rows is one and then empty ones. */
export type HostTable = { tag: string; rows: string[][] };
type Change = { from: HostTable; to: { tag: string; table: TableContent } | null };

const logic = (ctx: TableContext): LogicDocument => {
  const doc = ctx.api.WordControl?.m_oLogicDocument;
  if (!doc) throw new Error('Editor not ready');
  return doc;
};
const words = (s: unknown): string =>
  String(s ?? '')
    .replace(/\s+/g, ' ')
    .trim();

const isTag = (x: unknown): x is string => typeof x === 'string' && x.length <= 64 && TAG.test(x);
const isCount = (x: unknown, min: number, max: number): x is number =>
  Number.isInteger(x) && (x as number) >= min && (x as number) <= max;
const optional = (x: unknown, valid: (x: unknown) => boolean): boolean => x === undefined || valid(x);
const isColor = (x: unknown): boolean => typeof x === 'string' && /^[A-Fa-f0-9]{6}$/.test(x);
const isCell = (x: unknown): boolean => {
  const c = x as Cell | null | undefined;
  return (
    Boolean(c) &&
    typeof c!.text === 'string' &&
    c!.text.length <= MAX_TEXT &&
    !/[\u0000-\u001f\u007f\u2028\u2029]/.test(c!.text) &&
    optional(c!.right, (v) => typeof v === 'boolean') &&
    optional(c!.bold, (v) => typeof v === 'boolean')
  );
};
/** Merges inside the grid that do not touch each other. */
function validMerges(merges: unknown, rows: number, columns: number): boolean {
  if (!Array.isArray(merges)) return false;
  const taken = new Set<number>();
  return merges.every((m: Merge | null) => {
    if (!m || !isCount(m.row, 0, rows - 1) || !isCount(m.column, 0, columns - 1)) return false;
    if (!isCount(m.rows, 1, rows - m.row) || !isCount(m.columns, 1, columns - m.column)) return false;
    for (let r = m.row; r < m.row + m.rows; r++)
      for (let c = m.column; c < m.column + m.columns; c++) {
        if (taken.has(r * columns + c)) return false;
        taken.add(r * columns + c);
      }
    return true;
  });
}
export function validTable(x: unknown): x is TableContent {
  const t = x as TableContent | null | undefined;
  if (!t || !Array.isArray(t.cells) || !isCount(t.cells.length, 1, MAX_ROWS)) return false;
  const columns = Array.isArray(t.cells[0]) ? t.cells[0].length : 0;
  return (
    isCount(columns, 1, MAX_COLUMNS) &&
    t.cells.every((row) => Array.isArray(row) && row.length === columns && row.every(isCell)) &&
    optional(t.merges, (m) => validMerges(m, t.cells.length, columns)) &&
    optional(t.headerRows, (n) => isCount(n, 0, t.cells.length)) &&
    optional(
      t.widths,
      (w) =>
        Array.isArray(w) &&
        w.length === columns &&
        w.every((n) => Number.isFinite(n) && n >= 1) &&
        w.reduce((a, b) => a + b, 0) <= 101,
    ) &&
    optional(t.size, (n) => isCount(n, 12, 48)) &&
    optional(t.fill, isColor) &&
    optional(t.border, isColor)
  );
}
const validRead = (x: unknown): x is HostTable => {
  const t = x as HostTable | null | undefined;
  return (
    Boolean(t) &&
    isTag(t!.tag) &&
    Array.isArray(t!.rows) &&
    t!.rows.every((row) => Array.isArray(row) && row.every((c) => typeof c === 'string'))
  );
};

const paragraphsOf = (element: Element): Paragraph[] =>
  element.GetAllParagraphs?.({ All: true }) || (element.GetText ? [element as Paragraph] : []);
const isTableControl = (c: Control): boolean => isTag(c.GetTag()) && c.IsBlockLevel();
const tableAt = (c: Control): number => c.Content.Content.findIndex((e) => e.IsTable?.());
function read(control: Control): HostTable {
  const table = control.Content.Content[tableAt(control)] as Table | undefined;
  return {
    tag: control.GetTag() || '',
    rows: (table?.Content || []).map((row) =>
      row.Content.map((cell) =>
        words(
          cell.Content.Content.flatMap(paragraphsOf)
            .map((p) => p.GetText?.() ?? '')
            .join(' '),
        ),
      ),
    ),
  };
}
const same = (a: HostTable, b: HostTable): boolean =>
  a.tag === b.tag && JSON.stringify(a.rows) === JSON.stringify(b.rows);

/** The host tables of the open document. One without its table any more has no rows. */
export const listTables = (ctx: TableContext): HostTable[] =>
  logic(ctx).GetAllContentControls().filter(isTableControl).map(read);

function requireEditable(ctx: TableContext): void {
  if (ctx.api.canEdit?.() !== true) throw new Error('Editor unavailable or readonly');
}
function action(doc: LogicDocument, work: () => void): void {
  doc.StartAction(0);
  try {
    work();
  } finally {
    doc.Recalculate();
    doc.UpdateInterface();
    doc.UpdateSelection();
    doc.FinalizeAction();
  }
}

const rgb = (hex: string): [number, number, number] => [
  parseInt(hex.slice(0, 2), 16),
  parseInt(hex.slice(2, 4), 16),
  parseInt(hex.slice(4), 16),
];
function build({ builder }: TableContext, content: TableContent): unknown {
  const { cells, merges = [], headerRows = 0, widths, size, fill, border = '000000' } = content;
  const table = builder.CreateTable(cells[0]!.length, cells.length);
  table.SetWidth('percent', 100);
  for (const side of ['Top', 'Bottom', 'Left', 'Right', 'InsideH', 'InsideV'] as const)
    table[`SetTableBorder${side}`]('single', 4, 0, ...rgb(border));
  table.SetTableCellMarginTop(60);
  table.SetTableCellMarginBottom(60);
  table.SetTableCellMarginLeft(100);
  table.SetTableCellMarginRight(100);
  cells.forEach((line, r) => {
    const row = table.GetRow(r);
    if (r < headerRows) row.SetTableHeader(true);
    line.forEach(({ text, right, bold }, c) => {
      const cell = row.GetCell(c);
      if (widths) cell.SetWidth('percent', widths[c]!);
      if (fill && r < headerRows) cell.SetShd('clear', ...rgb(fill), false);
      const paragraph = cell.GetContent().GetElement(0);
      paragraph.SetSpacingBefore(0);
      paragraph.SetSpacingAfter(0);
      if (right) paragraph.SetJc('right');
      // Without it an empty cell would be as tall as the text of the document.
      if (size) paragraph.SetFontSize(size);
      if (!text) return;
      const run = paragraph.AddText(text);
      if (bold || r < headerRows) run.SetBold(true);
      if (size) run.SetFontSize(size);
    });
  });
  // From the last column: a merge moves the cells at its right, in every row it covers.
  for (const m of [...merges].sort((a, b) => b.column - a.column)) {
    const covered: BuilderCell[] = [];
    for (let r = m.row; r < m.row + m.rows; r++)
      for (let c = m.column; c < m.column + m.columns; c++) covered.push(table.GetRow(r).GetCell(c));
    if (covered.length < 2) continue;
    // The merged cell gets the empty paragraphs of the others.
    const content = table.MergeCells(covered)?.GetContent();
    for (let k = (content?.GetElementsCount() ?? 0) - 1; k > 0; k--) content!.RemoveElement(k);
  }
  return table.Table;
}

function moveTo(doc: LogicDocument, element: Element | undefined): void {
  const paragraph = element && paragraphsOf(element)[0];
  if (!paragraph) return;
  doc.RemoveSelection();
  paragraph.MoveCursorToStartPos();
  paragraph.Document_SetThisElementCurrent(false);
}

/** The block of the text the table goes after: the only one with `after`, the last one, or that of the cursor. */
function placeOf(doc: LogicDocument, after: unknown, at: unknown): number {
  if (typeof after !== 'string') {
    if (at === 'end') return doc.Content.length - 1;
    if (doc.GetDocPosType() !== MAIN_TEXT) throw new Error('Place the cursor in the text');
    return Math.min(doc.CurPos.ContentPos, doc.Content.length - 1);
  }
  const wanted = words(after);
  const found = wanted
    ? doc.Content.flatMap((element, i) =>
        paragraphsOf(element).flatMap((p) =>
          words(p.GetText?.())
            .split(wanted)
            .slice(1)
            .map(() => i),
        ),
      )
    : [];
  if (found.length !== 1) throw new Error(found.length ? 'Text found more than once' : 'Text not found');
  return found[0]!;
}

/**
 * Inserts a table after the paragraph of the cursor, at the end (`at: 'end'`) or
 * after the paragraph with the text `after`. A table never goes inside another one nor inside a control: it
 * goes right after them.
 */
export function insertTable(ctx: TableContext, payload: Record<string, unknown>): void {
  const { tag, table, title, after, at } = payload;
  if (!isTag(tag) || !validTable(table)) throw new Error('Invalid table');
  requireEditable(ctx);
  const doc = logic(ctx);
  const place = placeOf(doc, after, at);
  action(doc, () => {
    const { Sdt: control } = ctx.builder.CreateBlockLvlSdt();
    control.SetTag(tag);
    if (typeof title === 'string' && title.trim()) control.SetAlias(title.trim().slice(0, 64));
    control.Content.Internal_Content_Add(0, build(ctx, table));
    control.Content.Internal_Content_Remove(1, control.Content.Content.length - 1);
    // The user goes on writing below; a paragraph also keeps two tables apart.
    const next = doc.Content[place + 1];
    if (!next?.IsParagraph?.()) doc.Internal_Content_Add(place + 1, ctx.builder.CreateParagraph().Paragraph);
    doc.Internal_Content_Add(place + 1, control);
    moveTo(doc, doc.Content[place + 2]);
  });
}

/**
 * Applies `changes`, each to every table that still has the tag and the texts of
 * `from`: `to` is its new tag and table, or null to leave a plain table. All
 * together they are one undo step. Returns how many tables changed.
 */
export function updateTables(ctx: TableContext, payload: Record<string, unknown>): number {
  const changes = payload.changes as Change[];
  if (
    !Array.isArray(changes) ||
    !changes.length ||
    changes.length > MAX_CHANGES ||
    !changes.every((c) => c && validRead(c.from) && (c.to === null || (isTag(c.to?.tag) && validTable(c.to.table))))
  )
    throw new Error('Invalid table');
  const doc = logic(ctx);
  const work = doc
    .GetAllContentControls()
    .filter(isTableControl)
    .flatMap((control) => {
      const now = read(control);
      const change = now.rows.length ? changes.find((c) => same(c.from, now)) : undefined;
      return change ? [{ control, to: change.to }] : [];
    });
  if (!work.length) return 0;
  requireEditable(ctx);
  action(doc, () => {
    for (const { control, to } of work) {
      if (!to) {
        doc.RemoveContentControlWrapper(control.GetId());
        continue;
      }
      const at = tableAt(control);
      // A cursor inside the old table would be left in a table that is no longer in the document.
      const around = doc.GetContentControl()?.GetId() === control.GetId();
      control.Content.Internal_Content_Add(at, build(ctx, to.table));
      if (around) moveTo(doc, control.Content.Content[at]);
      control.Content.Internal_Content_Remove(at + 1, 1);
      control.SetTag(to.tag);
    }
  });
  return work.length;
}

export function requireHostTables(format: string): TableContext {
  if (format.toUpperCase() !== 'DOCX') throw new Error('Unsupported editor format');
  if (!isDocumentContentReady() || getDocumentOpenError() || getReadonlyMode()) {
    throw new Error('Editor unavailable or readonly');
  }
  const { api, win, history } = editorFrame<TableApi, { AscBuilder?: { Api?: Partial<Builder> } }>();
  const builder = win?.AscBuilder?.Api;
  if (!api || typeof builder?.CreateTable !== 'function' || typeof builder.CreateBlockLvlSdt !== 'function')
    throw new Error('Table SDK unavailable');
  return { api, builder: builder as Builder, history };
}
