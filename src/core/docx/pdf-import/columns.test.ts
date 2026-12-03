import { describe, expect, it } from 'vitest';
import { splitColumns, type ColumnBand } from './columns';
import { pageFlow } from './flow';
import { pageLines } from './lines';
import type { PdfFontInfo, PdfTextSpan } from '../../pdf/index';

const FONT: PdfFontInfo = {
	name: 'Arial',
	family: 'Arial',
	bold: false,
	italic: false,
	serif: false,
	monospace: false,
};
const span = (text: string, x: number, y: number, width: number, fontSize = 10): PdfTextSpan => ({
	text,
	x,
	y,
	width,
	fontSize,
	font: FONT,
	color: '#000000',
	angle: 0,
	rise: 0,
});
const AREA = { left: 70.8, right: 524.4 };
const WORDS = 'lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod';
/** A full line of the left column (70.8 to 279.8) or of the right one (315.4 to 524.4). */
const left = (y: number) => span(WORDS, 70.8, y, 209);
const right = (y: number) => span(WORDS, 315.4, y, 209);
const bandsOf = (spans: PdfTextSpan[]) => splitColumns(pageLines(0, spans).lines, AREA);

describe('column regions whose columns start on different baselines', () => {
	// The second column starts half a line lower: for six lines the baselines alternate between
	// the columns, no line has text on both sides of the gutter, then the columns meet again.
	const columns = (top: number) => [
		...Array.from({ length: 20 }, (_, k) => left(top + 12 * k)),
		...Array.from({ length: 6 }, (_, k) => right(top + 6 + 12 * k)),
		...Array.from({ length: 10 }, (_, k) => right(top + 96 + 12 * k)),
	];

	it('reads the alternating lines above the first shared baseline as columns', () => {
		const bands = bandsOf([span('Two columns that start apart', 240, 80, 130), ...columns(104)]);
		expect(bands.map((band) => band.kind)).toEqual(['single', 'columns']);
		expect(bands[0]!.kind === 'single' && bands[0]!.lines).toHaveLength(1);
		const band = bands[1] as ColumnBand;
		expect(band.columns.map((column) => column.length)).toEqual([20, 16]);
		expect(band.columns[0]![0]!.baseline).toBeCloseTo(104, 0);
		expect(band.columns[1]![0]!.baseline).toBeCloseTo(110, 0);
	});

	it('keeps the last line of a full-width paragraph above the columns out of them', () => {
		const bands = bandsOf([
			span(`${WORDS} ${WORDS} and more`, 70.8, 80, 453.6),
			span('the end of it', 70.8, 92, 60),
			...columns(116),
		]);
		expect(bands.map((band) => band.kind)).toEqual(['single', 'columns']);
		expect(bands[0]!.kind === 'single' && bands[0]!.lines).toHaveLength(2);
		expect((bands[1] as ColumnBand).columns.map((column) => column.length)).toEqual([20, 16]);
	});

	it('keeps a heading in the first column above columns that share their baselines out of them', () => {
		const bands = bandsOf([
			span('A heading', 70.8, 80, 50),
			...Array.from({ length: 12 }, (_, k) => [left(104 + 12 * k), right(104 + 12 * k)]).flat(),
		]);
		expect(bands.map((band) => band.kind)).toEqual(['single', 'columns']);
		expect(bands[0]!.kind === 'single' && bands[0]!.lines).toHaveLength(1);
	});

	it('starts a side column that begins lower than the main one at its own height', () => {
		// A narrow side column (70.8 to 200) whose first line sits 42 pt below the main column's.
		const side = (y: number) => span('lorem ipsum dolor', 70.8, y, 129);
		const main = (y: number) => span(`${WORDS} tempor incididunt`, 240, y, 284.4);
		const spans = [
			...Array.from({ length: 16 }, (_, k) => main(104 + 12 * k)),
			...Array.from({ length: 4 }, (_, k) => side(146 + 12 * k)),
			...Array.from({ length: 6 }, (_, k) => side(200 + 12 * k)),
		];
		const { lines } = pageLines(0, spans);
		const { items, layouts } = pageFlow({ lines, pictures: [] }, AREA, 10);
		expect(layouts.every((layout) => layout?.widths?.length === 2)).toBe(true);
		const [sideFirst, ...rest] = items;
		const mainFirst = rest.find((item) => item.kind === 'paragraph' && item.columnBreakBefore);
		expect(sideFirst?.kind === 'paragraph' && sideFirst.spaceBefore).toBeCloseTo(42, 0);
		expect(mainFirst?.kind === 'paragraph' && mainFirst.spaceBefore).toBe(0);
	});

	it('does not offset a column whose first line shares the first baseline of the region', () => {
		// A 20 pt heading tops the side column on the same baseline as the main column's 10 pt
		// text. Neither column starts lower than the region, whatever the heading's size.
		const side = (y: number) => span('lorem ipsum dolor', 70.8, y, 129);
		const main = (y: number) => span(`${WORDS} tempor incididunt`, 240, y, 284.4);
		const spans = [
			span('Heading', 70.8, 104, 80, 20),
			...Array.from({ length: 16 }, (_, k) => main(104 + 12 * k)),
			...Array.from({ length: 12 }, (_, k) => side(128 + 12 * k)),
		];
		const { lines } = pageLines(0, spans);
		const { items, layouts } = pageFlow({ lines, pictures: [] }, AREA, 10);
		expect(layouts.every((layout) => layout?.widths?.length === 2)).toBe(true);
		const [sideFirst, ...rest] = items;
		const mainFirst = rest.find((item) => item.kind === 'paragraph' && item.columnBreakBefore);
		expect(sideFirst?.kind === 'paragraph' && sideFirst.spaceBefore).toBe(0);
		expect(mainFirst?.kind === 'paragraph' && mainFirst.spaceBefore).toBe(0);
	});
});
