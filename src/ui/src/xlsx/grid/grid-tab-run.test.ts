// @vitest-environment jsdom
// Excel's data-entry pattern. After Tab, Tab, Tab across a row, Enter goes to the next row in the
// column where the Tab run started. The run lasts while the selection the last Tab made still
// stands: any other selection change (a click, an arrow key, a collaborator's shift) ends it, and
// Enter then moves straight down.
import { createWorkbook, getCell } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import { mountGrid } from './index';
import { createTestContext, type TestContext } from './test-context';

let dispose: (() => void) | undefined;
afterEach(() => {
	dispose?.();
	dispose = undefined;
	document.body.replaceChildren();
});

function setup() {
	const ctx = createTestContext(createWorkbook());
	const container = document.createElement('div');
	ctx.root.append(container);
	dispose = mountGrid(ctx, container);
	const sink = ctx.root.querySelector<HTMLTextAreaElement>('.xg-cell-field textarea')!;
	const key = (k: string, init: KeyboardEventInit = {}) =>
		sink.dispatchEvent(
			new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...init }),
		);
	const type = (text: string) => {
		sink.value = text;
		sink.setSelectionRange(text.length, text.length);
		sink.dispatchEvent(new Event('input', { bubbles: true }));
	};
	const select = (row: number, col: number) =>
		ctx.selection.set({
			sheet: 0,
			active: { row, col },
			anchor: { row, col },
			ranges: [{ start: { row, col }, end: { row, col } }],
		});
	return { ctx, key, type, select };
}

const at = (ctx: TestContext) => ctx.selection.get().active;

describe('Enter after a run of Tab', () => {
	it('returns to the column where the run started, one row down', () => {
		const { ctx, key, select } = setup();
		select(0, 1);
		key('Tab');
		key('Tab');
		key('Tab');
		expect(at(ctx)).toEqual({ row: 0, col: 4 });
		key('Enter');
		expect(at(ctx)).toEqual({ row: 1, col: 1 });
	});

	it('works while typing: type, Tab, type, Tab, type, Enter', () => {
		const { ctx, key, type, select } = setup();
		select(2, 0);
		type('a');
		key('Tab');
		type('b');
		key('Tab');
		type('c');
		key('Enter');
		const sheet = ctx.workbook()!.sheets[0]!;
		expect(['a', 'b', 'c'].map((_, i) => getCell(sheet, 2, i)?.value)).toEqual(['a', 'b', 'c']);
		expect(at(ctx)).toEqual({ row: 3, col: 0 });
	});

	it('is used once: a second Enter goes straight down', () => {
		const { ctx, key, select } = setup();
		select(0, 1);
		key('Tab');
		key('Tab');
		key('Enter');
		key('Enter');
		expect(at(ctx)).toEqual({ row: 2, col: 1 });
	});

	it('Shift+Tab runs leftwards and Enter still returns to where the run started', () => {
		const { ctx, key, select } = setup();
		select(0, 5);
		key('Tab', { shiftKey: true });
		key('Tab', { shiftKey: true });
		key('Enter');
		expect(at(ctx)).toEqual({ row: 1, col: 5 });
	});

	it('ends when the selection changes some other way', () => {
		const { ctx, key, select } = setup();
		select(0, 1);
		key('Tab');
		key('Tab');
		key('ArrowRight');
		key('Enter');
		expect(at(ctx)).toEqual({ row: 1, col: 4 });
		select(0, 7);
		key('Enter');
		expect(at(ctx)).toEqual({ row: 1, col: 7 });
	});

	it('Shift+Enter (up) does not use the run', () => {
		const { ctx, key, select } = setup();
		select(3, 1);
		key('Tab');
		key('Tab');
		key('Enter', { shiftKey: true });
		expect(at(ctx)).toEqual({ row: 2, col: 3 });
	});

	it('without a Tab run Enter moves straight down', () => {
		const { ctx, key, select } = setup();
		select(0, 3);
		key('Enter');
		expect(at(ctx)).toEqual({ row: 1, col: 3 });
	});
});
