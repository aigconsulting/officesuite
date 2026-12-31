import { getEditorApi } from './agent-plugin/editor-bridge';
import { isDocumentContentReady, getDocumentOpenError } from './onlyoffice/open-state';
import { getReadonlyMode } from './onlyoffice/readonly';

/**
 * Pictures of a Word document owned by the host page: the host inserts them once
 * and later replaces them by their tag, without touching anything else. Each one
 * is an inline content control whose tag is `<key>:<version>`; the control holds
 * one or more pictures (a tall drawing comes in pieces that fit a page).
 *
 * The control is a plain one, not a "picture" control: after a reopen the vendor
 * writes attributes on `<w:picture>` that are not part of the OOXML schema.
 *
 * The SDK methods below are internal; they were checked in the real editor
 * (test/e2e/host-picture.spec.ts).
 */

const TAG = /^[a-z]+:[A-Za-z0-9-]{1,40}:[a-f0-9]{8}$/;
const KEY = /^[a-z]+:[A-Za-z0-9-]{1,40}$/;
const PNG = /^data:image\/png;base64,[A-Za-z0-9+/]+={0,2}$/;
const MAX_IMAGES = 20;
const MAX_CHARS = 7_000_000;
const MM_PER_PX = 25.4 / 96;
const INLINE = 2; // c_oAscSdtLevelType.Inline

export type HostImage = { src: string; width: number; height: number };
type Size = { W: number; H: number };

type Drawing = {
  Extent?: Size;
  docPr?: { setDescr?: (text: string) => void };
  Set_GraphicObject: (o: unknown) => void;
};
type Paragraph = {
  IsEmpty: () => boolean;
  IsCursorAtBegin: () => boolean;
  GetText?: () => string;
  Get_SectPr?: () => { GetContentFrameWidth?: () => number; GetContentFrameHeight?: () => number } | null;
  MoveCursorToEndPos: () => void;
  Document_SetThisElementCurrent: (update: boolean) => void;
  RemoveNumPr?: () => void;
  X?: number;
  XLimit?: number;
};
type Run = { Content?: unknown[]; RemoveFromContent?: (at: number, count: number, update?: boolean) => void };
type Control = {
  Content: Run[];
  GetId: () => string;
  GetTag: () => string | undefined;
  SetTag: (tag: string) => void;
  SetShowingPlcHdr: (on: boolean) => void;
  GetParagraph?: () => Paragraph | null;
  GetAllDrawingObjects: () => Drawing[];
  AddToContent: (at: number, item: unknown) => void;
  RemoveFromContent: (at: number, count: number) => void;
};
type LogicDocument = {
  GetAllContentControls: () => Control[];
  GetAllParagraphs: (options?: unknown) => Paragraph[];
  GetCurrentParagraph: () => Paragraph | null;
  GetDrawingDocument: () => unknown;
  DrawingObjects: {
    createImage: (src: string, x: number, y: number, w: number, h: number) => { setParent: (d: unknown) => void };
  };
  RemoveSelection: () => void;
  MoveCursorToEndPos: () => void;
  MoveCursorLeft: (add: boolean, word: boolean) => void;
  MoveCursorRight: (add: boolean, word: boolean) => void;
  AddNewParagraph: () => void;
  StartAction: (description: number) => void;
  FinalizeAction: () => void;
  Recalculate: () => void;
  UpdateInterface: () => void;
  UpdateSelection: () => void;
  IsSelectionLocked?: (type: unknown) => boolean;
};
export type PictureApi = {
  canEdit?: () => unknown;
  WordControl?: { m_oLogicDocument?: LogicDocument };
  asc_checkImageUrlAndAction: (src: string, done: (image: unknown) => void) => void;
  asc_AddContentControl: (level: number, pr: unknown) => { InternalId?: string } | null;
};
type Sdk = {
  CContentControlPr: new () => { Tag?: string };
  ParaDrawing: new (w: number, h: number, g: null, drawing: unknown, doc: unknown, parent: null) => Drawing;
  CRun: new (paragraph: unknown, math: boolean) => { AddToContent: (at: number, item: unknown) => void };
};
type EditHistory = { Index: number; Points: Array<{ Items?: unknown[] }> };
export type PictureContext = { api: PictureApi; sdk: Sdk; history?: EditHistory };

// Where the edit history stood when the host last took the file. The vendor's own "modified" flag cannot tell: an
// export does not clear it, so it stays set after the first save.
const savedAt = new WeakMap<object, string>();
const position = (history: EditHistory): string =>
  `${history.Index}:${history.Points[history.Index]?.Items?.length ?? 0}`;
const NO_EDITS = '-1:0';

/** Edits made after the last file given to the host, or null when the editor does not say. */
export function hasUnsavedEdits({ api, history }: PictureContext): boolean | null {
  return history ? position(history) !== (savedAt.get(api) ?? NO_EDITS) : null;
}

/** Call it before the export; the returned function records it once the host has the file. */
export function trackSave(): () => void {
  try {
    const { api, history } = editorParts();
    if (!api || !history) return () => {};
    const at = position(history);
    return () => void savedAt.set(api, at);
  } catch {
    return () => {};
  }
}

const logic = (ctx: PictureContext): LogicDocument => {
  const doc = ctx.api.WordControl?.m_oLogicDocument;
  if (!doc) throw new Error('Editor not ready');
  return doc;
};

export function validImages(images: unknown): images is HostImage[] {
  return (
    Array.isArray(images) &&
    images.length > 0 &&
    images.length <= MAX_IMAGES &&
    images.every(
      (x) =>
        x &&
        typeof x === 'object' &&
        typeof x.src === 'string' &&
        PNG.test(x.src) &&
        [x.width, x.height].every((n) => typeof n === 'number' && Number.isFinite(n) && n >= 1 && n <= 5000),
    ) &&
    images.reduce((n, x) => n + x.src.length, 0) <= MAX_CHARS
  );
}

/** The host pictures of the document. A control whose picture was deleted by the user is no longer one. */
const pictures = (doc: LogicDocument): Control[] =>
  doc.GetAllContentControls().filter((c) => TAG.test(c.GetTag() || '') && c.GetAllDrawingObjects().length > 0);

/** The tags of the host pictures in the open document, in the order of the text. */
export function listPictures(ctx: PictureContext): string[] {
  return pictures(logic(ctx)).map((c) => c.GetTag() || '');
}

/** Millimetres of a picture: its natural size, or `width`, always inside the text area. */
export function fitSize(image: HostImage, area: Size, width?: number): Size {
  const ratio = image.height / image.width;
  const W = Math.min(width || image.width * MM_PER_PX, area.W, area.H / ratio);
  return { W, H: W * ratio };
}

function textArea(paragraph: Paragraph | null | undefined): Size {
  const section = paragraph?.Get_SectPr?.();
  const page = section?.GetContentFrameWidth?.() || 170;
  // In a table cell the room is the cell's.
  const own = (paragraph?.XLimit ?? 0) - (paragraph?.X ?? 0);
  // A little room is left for the line around the picture, or it would move to the next page and overflow it.
  return { W: own > 10 ? Math.min(page, own) : page, H: (section?.GetContentFrameHeight?.() || 247) - 8 };
}

const load = (api: PictureApi, src: string): Promise<void> =>
  new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('Picture not loaded')), 15000);
    api.asc_checkImageUrlAndAction(src, () => {
      clearTimeout(timer);
      resolve();
    });
  });

function fill(ctx: PictureContext, control: Control, images: HostImage[], alt: string, tag: string, width?: number) {
  const doc = logic(ctx);
  const paragraph = control.GetParagraph?.() || null;
  const area = textArea(paragraph);
  let at = 0;
  const own = control.GetAllDrawingObjects() as unknown[];
  if (own.length) {
    // Only the pictures are replaced: what the user typed next to them inside the control stays.
    at = control.Content.findIndex((run) => run.Content?.some((x) => own.includes(x)));
    if (at < 0) throw new Error('Unsupported picture');
    if (!own.includes(control.Content[at]!.Content![0])) at += 1;
    for (const run of control.Content)
      for (let i = (run.Content?.length ?? 0) - 1; i >= 0; i--)
        if (own.includes(run.Content![i])) run.RemoveFromContent!(i, 1, true);
  } else control.RemoveFromContent(0, control.Content.length); // the placeholder text of a new control
  images.forEach((image, i) => {
    const { W, H } = fitSize(image, area, width);
    const drawing = new ctx.sdk.ParaDrawing(W, H, null, doc.GetDrawingDocument(), doc, null);
    const picture = doc.DrawingObjects.createImage(image.src, 0, 0, W, H);
    picture.setParent(drawing);
    drawing.Set_GraphicObject(picture);
    drawing.docPr?.setDescr?.(alt);
    const run = new ctx.sdk.CRun(paragraph, false);
    run.AddToContent(0, drawing);
    control.AddToContent(at + i, run);
  });
  control.SetShowingPlcHdr(false);
  control.SetTag(tag);
}

function action<T>(doc: LogicDocument, work: () => T): T {
  doc.StartAction(0);
  try {
    return work();
  } finally {
    doc.Recalculate();
    doc.UpdateInterface();
    doc.UpdateSelection();
    doc.FinalizeAction();
  }
}

const readAlt = (alt: unknown): string => (typeof alt === 'string' ? alt.slice(0, 2000) : '');
const words = (s: unknown): string =>
  String(s ?? '')
    .replace(/\s+/g, ' ')
    .trim();

/**
 * Inserts the pictures in a paragraph of their own: at the cursor, at the end of
 * the document (`end`), or after the only paragraph that contains `after`.
 */
export async function insertPicture(ctx: PictureContext, payload: Record<string, unknown>): Promise<void> {
  const { tag, images, at, after } = payload;
  if (typeof tag !== 'string' || !TAG.test(tag) || !validImages(images)) throw new Error('Invalid picture');
  for (const image of images) await load(ctx.api, image.src);
  if (ctx.api.canEdit?.() !== true) throw new Error('Editor unavailable or readonly');
  const doc = logic(ctx);
  let target: Paragraph | null = null;
  if (typeof after === 'string') {
    const wanted = words(after);
    const found = wanted
      ? doc.GetAllParagraphs({ All: true }).filter((p) => words(p.GetText?.()).includes(wanted))
      : [];
    if (found.length !== 1) throw new Error(found.length ? 'Text found more than once' : 'Text not found');
    target = found[0];
  }
  action(doc, () => {
    doc.RemoveSelection();
    if (target) {
      target.MoveCursorToEndPos();
      target.Document_SetThisElementCurrent(true);
    } else if (at === 'end') doc.MoveCursorToEndPos();
    // Never inside another host picture: right after it.
    for (const c of doc.GetAllContentControls())
      if (TAG.test(c.GetTag() || '') && c.GetParagraph?.() === doc.GetCurrentParagraph()) {
        c.GetParagraph!()!.MoveCursorToEndPos();
        break;
      }
    let paragraph = doc.GetCurrentParagraph();
    if (!paragraph) throw new Error('Place the cursor in the text');
    if (!paragraph.IsEmpty()) {
      if (!paragraph.IsCursorAtBegin()) doc.AddNewParagraph();
      paragraph = doc.GetCurrentParagraph();
      if (paragraph && !paragraph.IsEmpty()) {
        doc.AddNewParagraph();
        doc.MoveCursorLeft(false, false);
      }
    }
    doc.GetCurrentParagraph()?.RemoveNumPr?.();
    const known = new Set(doc.GetAllContentControls().map((c) => c.GetId()));
    const pr = new ctx.sdk.CContentControlPr();
    pr.Tag = tag;
    ctx.api.asc_AddContentControl(INLINE, pr);
    const control = doc.GetAllContentControls().find((c) => !known.has(c.GetId()));
    if (!control) throw new Error('Picture not inserted');
    fill(ctx, control, images, readAlt(payload.alt), tag);
    const own = control.GetParagraph?.();
    doc.RemoveSelection();
    own?.MoveCursorToEndPos();
    own?.Document_SetThisElementCurrent(true);
  });
}

/** Replaces every picture of `key` that is not at this version yet. The width set by the user is kept. */
export async function updatePictures(ctx: PictureContext, payload: Record<string, unknown>): Promise<number> {
  const { key, tag, images } = payload;
  if (
    typeof key !== 'string' ||
    !KEY.test(key) ||
    typeof tag !== 'string' ||
    !TAG.test(tag) ||
    !tag.startsWith(key + ':') ||
    !validImages(images)
  )
    throw new Error('Invalid picture');
  const doc = logic(ctx);
  const old = () =>
    pictures(doc).filter((c) => {
      const t = c.GetTag() || '';
      return t.startsWith(key + ':') && t !== tag;
    });
  if (!old().length) return 0;
  for (const image of images) await load(ctx.api, image.src);
  if (ctx.api.canEdit?.() !== true) throw new Error('Editor unavailable or readonly');
  // Read again: the user may have removed one while the pictures were loading.
  const list = old();
  if (!list.length) return 0;
  action(doc, () => {
    for (const control of list)
      fill(ctx, control, images, readAlt(payload.alt), tag, control.GetAllDrawingObjects()[0]?.Extent?.W);
  });
  return list.length;
}

type EditorWindow = {
  AscCommon?: { CContentControlPr?: unknown; History?: EditHistory };
  AscWord?: { ParaDrawing?: unknown; CRun?: unknown };
};
function editorParts(): { api: PictureApi | null; win: EditorWindow | null; history?: EditHistory } {
  const api = getEditorApi() as unknown as PictureApi | null;
  const frame = Array.from(document.querySelectorAll('iframe')).find((f) => {
    try {
      return (f.contentWindow as unknown as { editor?: unknown })?.editor === api;
    } catch {
      return false;
    }
  });
  const win = (frame?.contentWindow as unknown as EditorWindow) || null;
  const history = win?.AscCommon?.History;
  return { api, win, history: Array.isArray(history?.Points) ? history : undefined };
}

export function requireHostPictures(format: string): PictureContext {
  if (format.toUpperCase() !== 'DOCX') throw new Error('Unsupported editor format');
  if (!isDocumentContentReady() || getDocumentOpenError() || getReadonlyMode()) {
    throw new Error('Editor unavailable or readonly');
  }
  const { api, win, history } = editorParts();
  const sdk = {
    CContentControlPr: win?.AscCommon?.CContentControlPr,
    ParaDrawing: win?.AscWord?.ParaDrawing,
    CRun: win?.AscWord?.CRun,
  };
  if (!api || Object.values(sdk).some((x) => typeof x !== 'function')) throw new Error('Picture SDK unavailable');
  return { api, sdk: sdk as Sdk, history };
}
