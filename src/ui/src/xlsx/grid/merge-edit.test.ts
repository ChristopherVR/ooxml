// @vitest-environment jsdom
import { createWorkbook, getCell, putCell } from 'ooxml-core/xlsx';
import { afterEach, expect, it } from 'vitest';
import { mountGrid } from './index';
import { createTestContext } from './test-context';

let dispose: (() => void) | undefined;
afterEach(() => {
	dispose?.();
	dispose = undefined;
	document.body.replaceChildren();
});

it('edits a merged cell at its top-left anchor wherever it was entered (#714)', () => {
	const wb = createWorkbook();
	const ws = wb.sheets[0]!;
	putCell(ws, 0, 0, { value: 'anchor' });
	ws.merges.push({ start: { row: 0, col: 0 }, end: { row: 1, col: 2 } });
	const ctx = createTestContext(wb);
	const container = document.createElement('div');
	ctx.root.append(container);
	dispose = mountGrid(ctx, container);
	const b2 = { row: 1, col: 1 };
	ctx.selection.set({ active: b2, anchor: b2, ranges: [{ start: b2, end: b2 }] });
	const grid = ctx.grid()!;
	grid.beginEdit();
	const field = ctx.root.querySelector<HTMLTextAreaElement>('.xg-editor-host textarea');
	expect(field?.value).toBe('anchor');
	field!.value = 'changed';
	field!.dispatchEvent(new Event('input', { bubbles: true }));
	expect(grid.commitEdit()).toBe(true);
	expect(getCell(ws, 0, 0)?.value).toBe('changed');
	expect(getCell(ws, 1, 1)).toBeUndefined();
});
