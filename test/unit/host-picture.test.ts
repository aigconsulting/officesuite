import { describe, expect, it, vi } from 'vitest';
import { fitSize, insertPicture, listPictures, updatePictures, validImages } from '../../lib/host-picture';
import type { PictureContext } from '../../lib/host-picture';

// The SDK side is covered in the real editor (test/e2e/host-picture.spec.ts); here only the rules of our own.
const PNG = 'data:image/png;base64,AAAA';
const image = { src: PNG, width: 640, height: 320 };
const KEY = 'gantt:abc-1';

function context(controls: Array<{ tag: string; pictures: number }>, canEdit = true) {
  const StartAction = vi.fn();
  const ctx = {
    api: {
      canEdit: () => canEdit,
      asc_checkImageUrlAndAction: (_src: string, done: () => void) => done(),
      WordControl: {
        m_oLogicDocument: {
          StartAction,
          GetAllContentControls: () =>
            controls.map((c) => ({ GetTag: () => c.tag, GetAllDrawingObjects: () => Array(c.pictures).fill({}) })),
        },
      },
    },
    sdk: {},
  } as unknown as PictureContext;
  return { ctx, StartAction };
}

describe('host pictures', () => {
  it('accepts only inline PNG pictures of a sensible size and number', () => {
    expect(validImages([image])).toBe(true);
    for (const bad of [
      undefined,
      [],
      [null],
      Array(21).fill(image),
      [{ ...image, src: 'https://example.com/a.png' }],
      [{ ...image, src: 'data:image/svg+xml;base64,AAAA' }],
      [{ ...image, width: 0 }],
      [{ ...image, height: Number.NaN }],
      [{ ...image, src: 'data:image/png;base64,' + 'A'.repeat(7_000_000) }],
    ])
      expect(validImages(bad)).toBe(false);
  });

  it('keeps the proportions inside the text area, at the width the user chose', () => {
    expect(fitSize(image, { W: 100, H: 200 })).toEqual({ W: 100, H: 50 });
    expect(fitSize(image, { W: 300, H: 200 }, 80)).toEqual({ W: 80, H: 40 });
    expect(fitSize({ ...image, height: 6400 / 2 }, { W: 170, H: 200 }, 170)).toEqual({ W: 40, H: 200 });
  });

  it('lists only host pictures that still hold a picture', () => {
    const { ctx } = context([
      { tag: `${KEY}:00000001`, pictures: 1 },
      { tag: `${KEY}:00000001`, pictures: 0 },
      { tag: 'somebody else', pictures: 1 },
    ]);
    expect(listPictures(ctx)).toEqual([`${KEY}:00000001`]);
  });

  it('does not touch the document when nothing is to update', async () => {
    const { ctx, StartAction } = context([
      { tag: `${KEY}:00000002`, pictures: 1 },
      { tag: 'gantt:abc-10:00000001', pictures: 1 },
    ]);
    expect(await updatePictures(ctx, { key: KEY, tag: `${KEY}:00000002`, images: [image] })).toBe(0);
    expect(StartAction).not.toHaveBeenCalled();
  });

  it('refuses invalid tags and a document that cannot be edited', async () => {
    const { ctx, StartAction } = context([{ tag: `${KEY}:00000001`, pictures: 1 }], false);
    const next = { key: KEY, tag: `${KEY}:00000002`, images: [image] };
    await expect(updatePictures(ctx, { ...next, tag: 'gantt:other:00000002' })).rejects.toThrow('Invalid picture');
    await expect(insertPicture(ctx, { tag: 'free text', images: [image] })).rejects.toThrow('Invalid picture');
    await expect(updatePictures(ctx, next)).rejects.toThrow('readonly');
    await expect(insertPicture(ctx, next)).rejects.toThrow('readonly');
    expect(StartAction).not.toHaveBeenCalled();
  });
});
