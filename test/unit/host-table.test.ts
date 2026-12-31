import { describe, expect, it, vi } from 'vitest';
import { insertTable, updateTables, validTable } from '../../lib/host-table';
import type { TableContext } from '../../lib/host-table';

// The SDK side is covered in the real editor (test/e2e/host-table.spec.ts); here only the rules of our own.
const TAG = 'foglio:0a1b2c3d-0000-4000-8000-000000000001:11112222:00000001';
const cell = (text: string) => ({ text });
const grid = (rows: number, columns: number) =>
  Array.from({ length: rows }, () => Array.from({ length: columns }, () => cell('x')));

describe('host tables', () => {
  it('accepts a full grid within the limits', () => {
    expect(validTable({ cells: grid(100, 10), headerRows: 1, size: 18, fill: 'E6F0FA' })).toBe(true);
    expect(validTable({ cells: grid(2, 2), widths: [60, 40] })).toBe(true);
    for (const wrong of [
      null,
      { cells: [] },
      { cells: [[]] },
      { cells: grid(101, 1) },
      { cells: grid(1, 11) },
      { cells: [[cell('a'), cell('b')], [cell('c')]] },
      { cells: [[cell('two\nlines')]] },
      { cells: [[{ text: 1 }]] },
      { cells: grid(2, 2), widths: [100] },
      { cells: grid(2, 2), widths: [90, 90] },
      { cells: grid(2, 2), headerRows: 3 },
      { cells: grid(2, 2), fill: 'red' },
    ])
      expect(validTable(wrong), JSON.stringify(wrong)?.slice(0, 80)).toBe(false);
  });

  it('accepts merges inside the grid that do not overlap', () => {
    const merges = (...list: number[][]) => ({
      cells: grid(3, 3),
      merges: list.map(([row, column, rows, columns]) => ({ row, column, rows, columns })),
    });
    expect(validTable(merges([0, 0, 1, 3], [1, 0, 2, 1]))).toBe(true);
    expect(validTable(merges([0, 0, 1, 4]))).toBe(false);
    expect(validTable(merges([0, 0, 2, 2], [1, 1, 1, 1]))).toBe(false);
  });

  it('checks tags and permission before touching the document', () => {
    const StartAction = vi.fn();
    const doc = { StartAction, GetAllContentControls: () => [] };
    const ctx = {
      api: { canEdit: () => false, WordControl: { m_oLogicDocument: doc } },
      builder: {},
    } as unknown as TableContext;
    const table = { cells: grid(1, 1) };
    expect(() => insertTable(ctx, { tag: 'dato:pec:00000001', table })).toThrow('Invalid table');
    expect(() => insertTable(ctx, { tag: TAG, table })).toThrow('readonly');
    expect(() => updateTables(ctx, { changes: [] })).toThrow('Invalid table');
    expect(() => updateTables(ctx, { changes: [{ from: { tag: TAG, rows: ['x'] }, to: null }] })).toThrow('Invalid');
    expect(updateTables(ctx, { changes: [{ from: { tag: TAG, rows: [['x']] }, to: { tag: TAG, table } }] })).toBe(0);
    expect(StartAction).not.toHaveBeenCalled();
  });
});
