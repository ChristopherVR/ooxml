// @vitest-environment jsdom
// Text read right to left in the grid, its editor and the printed page.
import { createEditSession, createWorkbook, type Alignment } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it } from 'vitest';
import { buildPrintHtml } from '../print-pages';
import type { GridView } from './grid-view';
import { mountGrid } from './index';
import { createTestContext } from './test-context';

const HEBREW = 'שלום abc';
let dispose: (() => void) | undefined;
afterEach(() => {
	dispose?.();
	dispose = undefined;
	document.body.replaceChildren();
});

function book(text: string, alignment?: Alignment, rightToLeft = false) {
	const workbook = createWorkbook();
	const at = { row: 1, col: 2 };
	const edit = createEditSession(workbook);
	edit.setCellInput(0, at.row, at.col, text);
	if (alignment) edit.applyStyle(0, [{ start: at, end: at }], { alignment });
	if (rightToLeft) workbook.sheets[0]!.view.rightToLeft = true;
	return workbook;
}

function mount(...options: Parameters<typeof book>) {
	const ctx = createTestContext(book(...options));
	const container = document.createElement('div');
	ctx.root.append(container);
	dispose = mountGrid(ctx, container);
	const { view } = ctx.grid() as unknown as { view: GridView };
	view.paint();
	const box = [...view.root.querySelectorAll<HTMLElement>('.xg-t')].find(
		(node) => node.textContent,
	)!;
	return { ctx, view, box, text: box.firstElementChild as HTMLElement };
}

describe('text read right to left', () => {
	it('starts at the right of its cell and runs over the cells on its left', () => {
		const { box, text } = mount(`${HEBREW} ${'א'.repeat(60)}`);
		expect(text.style.direction).toBe('rtl');
		expect(box.style.justifyContent).toBe('flex-end');
		expect(parseFloat(box.style.left)).toBeLessThan(0);
		expect(box.style.direction).toBe('');
	});

	it('keeps its indent and its last line at the right', () => {
		const indented = mount(HEBREW, { indent: 2 }).box.style;
		expect(parseFloat(indented.paddingRight)).toBeGreaterThan(parseFloat(indented.paddingLeft));
		dispose?.();
		const justified = mount(HEBREW, { horizontal: 'justify' });
		expect(justified.box.style.justifyContent).toBe('flex-end');
		expect(justified.text.style.direction).toBe('rtl');
	});

	it('says nothing about other text, on a right-to-left sheet too', () => {
		for (const rightToLeft of [false, true]) {
			const { box, text } = mount('abc', undefined, rightToLeft);
			expect(text.style.direction).toBe('');
			expect(box.style.justifyContent).toBe('flex-start');
			dispose?.();
		}
		expect(mount(HEBREW, { readingOrder: 1 }).text.style.direction).toBe('');
	});

	it('keeps its side when its reading order is set', () => {
		const latin = mount('abc', { readingOrder: 2 });
		expect(latin.text.style.direction).toBe('rtl');
		expect(latin.box.style.justifyContent).toBe('flex-start');
		dispose?.();
		expect(mount(HEBREW, { readingOrder: 1 }).box.style.justifyContent).toBe('flex-end');
		dispose?.();
		const justified = mount('abc', { horizontal: 'justify', readingOrder: 2 });
		expect(justified.box.style.justifyContent).toBe('flex-start');
		expect(justified.text.style.getPropertyValue('text-align-last')).toBe('left');
		dispose?.();
		expect(mount(HEBREW, { horizontal: 'distributed' }).box.style.justifyContent).toBe('flex-end');
	});

	it('is edited in its direction, growing to the left', () => {
		const { ctx, view } = mount(HEBREW);
		const at = { row: 1, col: 2 };
		ctx.selection.set({ sheet: 0, active: at, anchor: at, ranges: [{ start: at, end: at }] });
		view.paint();
		const cell = view.geometry.rangeBox({ start: at, end: at });
		const input = view.root.querySelector('textarea')!;
		const field = input.parentElement!;
		const host = field.parentElement!;
		const type = (value: string) => {
			input.value = value;
			input.dispatchEvent(new Event('input', { bubbles: true }));
		};
		type('א');
		expect(field.dir).toBe('rtl');
		type('א'.repeat(20));
		const right = () => parseFloat(host.style.left) + parseFloat(host.style.width);
		expect(right()).toBeCloseTo(cell.x + cell.w, 0);
		expect(parseFloat(host.style.left)).toBeLessThan(cell.x - 5);
		type('=A1&"א"');
		expect(field.dir).toBe('ltr');
		type('abc');
		expect(field.dir).toBe('ltr');
		expect(parseFloat(host.style.left)).toBeCloseTo(cell.x - 1, 0);
	});

	it('prints the start of a text that is cut off, on the side it is at', () => {
		const cell = (...options: Parameters<typeof book>) => {
			const html = buildPrintHtml(book(...options), 0, 'T');
			const doc = new DOMParser().parseFromString(html, 'text/html');
			return [...doc.querySelectorAll('td')].find((td) => td.textContent)!;
		};
		const latin = cell('a long text!', { readingOrder: 2 });
		expect(latin.style.textAlign).toBe('left');
		// The last declaration counts: the box runs to the right, the text from the right.
		expect(latin.style.direction).toBe('ltr');
		expect(latin.querySelector('span')!.dir).toBe('rtl');
		const hebrew = cell(HEBREW, { readingOrder: 1 });
		expect(hebrew.style.textAlign).toBe('right');
		expect(hebrew.style.direction).toBe('rtl');
		expect(hebrew.querySelector('span')!.dir).toBe('ltr');
		for (const [text, alignment] of [
			[HEBREW, undefined],
			['abc', undefined],
			['abc', { horizontal: 'right' }],
			['abc', { readingOrder: 2, wrapText: true }],
		] as const)
			expect(cell(text, alignment).querySelector('span')).toBeNull();
	});

	it('prints as it is shown', () => {
		const style = (...options: Parameters<typeof book>) => {
			const html = buildPrintHtml(book(...options), 0, 'T');
			const doc = new DOMParser().parseFromString(html, 'text/html');
			return [...doc.querySelectorAll('td')].find((td) => td.textContent)!.style;
		};
		for (const rightToLeft of [false, true]) {
			const hebrew = style(HEBREW, { indent: 1 }, rightToLeft);
			expect(hebrew.direction).toBe('rtl');
			expect(hebrew.textAlign).toBe('right');
			expect(parseFloat(hebrew.paddingRight)).toBeGreaterThan(5);
			// Excel measures the indent from the side of the text, whatever its direction.
			for (const [text, alignment] of [
				[`1 ${HEBREW}`, { indent: 1 }],
				[HEBREW, { indent: 1, readingOrder: 1 }],
				['abc', { horizontal: 'right', indent: 1 }],
			] as const) {
				const at = style(text, alignment, rightToLeft);
				expect(at.textAlign).toBe('right');
				expect(parseFloat(at.paddingRight)).toBeGreaterThan(5);
				expect(at.paddingLeft).toBe('');
			}
			const latin = style('abc', undefined, rightToLeft);
			expect(latin.direction).toBe(rightToLeft ? 'ltr' : '');
			expect(latin.textAlign).toBe('left');
		}
	});
});
