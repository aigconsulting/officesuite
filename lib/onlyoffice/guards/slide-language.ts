/**
 * The language of a presentation, in the status bar.
 *
 * With no text selected the slide editor shows the default language of the
 * file, which it reads only from the tenth level of the default text style
 * (`defPPr` in presentation.xml). The converter does not hand that level over
 * for a PPTX, so a presentation written entirely in Italian still says
 * "English - United States" until the user clicks on a text. The language of
 * the first level does arrive, and it is the one new text boxes take: use it
 * when the tenth level says nothing. A language picked from the status bar is
 * stored in the tenth level, so it still wins.
 */
type TextLevel = { DefaultRunPr?: { Lang?: { Val?: unknown } } } | null | undefined;
type Presentation = {
  defaultTextStyle?: { levels?: TextLevel[] } | null;
  GetDefaultLanguage?: () => number;
  Document_UpdateInterfaceState?: () => void;
  __ooSlideLanguage?: boolean;
};

const languageOf = (level: TextLevel): number | null => {
  const value = level?.DefaultRunPr?.Lang?.Val;
  return typeof value === 'number' ? value : null;
};

export function installSlideLanguage(win: Window): boolean {
  if (!/\/presentationeditor\//.test(win.location.pathname)) return false;
  const api = (win as unknown as { Asc?: { editor?: { WordControl?: { m_oLogicDocument?: Presentation } } } }).Asc
    ?.editor;
  const presentation = api?.WordControl?.m_oLogicDocument;
  const original = presentation?.GetDefaultLanguage;
  if (!presentation || typeof original !== 'function') return false;
  if (presentation.__ooSlideLanguage) return true;

  presentation.GetDefaultLanguage = function (this: Presentation) {
    const levels = this.defaultTextStyle?.levels;
    if (languageOf(levels?.[9]) !== null) return original.call(this);
    return languageOf(levels?.[0]) ?? original.call(this);
  };
  presentation.__ooSlideLanguage = true;
  return true;
}

/** The status bar was filled in before the default text style was known. */
export function refreshSlideLanguage(): void {
  for (let i = 0; i < window.frames.length; i++) {
    try {
      const win = window.frames[i] as Window & {
        Asc?: { editor?: { WordControl?: { m_oLogicDocument?: Presentation } } };
      };
      if (installSlideLanguage(win)) win.Asc?.editor?.WordControl?.m_oLogicDocument?.Document_UpdateInterfaceState?.();
    } catch {
      // cross-origin frame -- not the editor, skip
    }
  }
}
