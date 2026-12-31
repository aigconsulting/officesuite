import { describe, expect, it, vi } from 'vitest';
import { installSlideLanguage } from '../../lib/onlyoffice/guards/slide-language';

const IT = 1040;
const EN = 1033;
const level = (value?: number) => ({ DefaultRunPr: { Lang: { Val: value } } });

function frame(levels: unknown[], path = '/web-apps/apps/presentationeditor/main/index.html') {
  const presentation = { defaultTextStyle: { levels }, GetDefaultLanguage: vi.fn(() => EN) };
  const win = {
    location: { pathname: path },
    Asc: { editor: { WordControl: { m_oLogicDocument: presentation } } },
  } as unknown as Window;
  return { presentation, win };
}

describe('default language of a presentation', () => {
  it('is the one of the first level when the file has no other', () => {
    const { presentation, win } = frame([level(IT)]);
    expect(installSlideLanguage(win)).toBe(true);
    expect(installSlideLanguage(win)).toBe(true);
    expect(presentation.GetDefaultLanguage()).toBe(IT);
  });

  it('stays the one the user picked, or English when the file says nothing', () => {
    const picked = frame([level(IT), ...Array(8).fill(null), level(EN)]);
    installSlideLanguage(picked.win);
    expect(picked.presentation.GetDefaultLanguage()).toBe(EN);
    const silent = frame([level(), null]);
    installSlideLanguage(silent.win);
    expect(silent.presentation.GetDefaultLanguage()).toBe(EN);
  });

  it('leaves the other editors alone', () => {
    const { presentation, win } = frame([level(IT)], '/web-apps/apps/documenteditor/main/index.html');
    expect(installSlideLanguage(win)).toBe(false);
    expect(presentation.GetDefaultLanguage()).toBe(EN);
  });
});
