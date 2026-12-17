import { describe, expect, it } from 'vitest';
import {
	createDocument,
	eighthPoints,
	twips,
	type Paragraph,
	type Table,
	type TableBorderSide,
} from '../index';
import { border } from './adapt-table';
import { createFakeMeasurer, layoutDocumentModel } from './index';

const measurer = createFakeMeasurer();
const PT = 96 / 72;
const paragraph = (id: string): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text: 'Text' }],
	spacingBeforeTwips: twips(0),
	spacingAfterTwips: twips(0),
});
const double = (size: number): TableBorderSide => ({
	style: 'double',
	sizeEighthPoints: eighthPoints(size),
	color: '0000FF',
});
const single = (size: number): TableBorderSide => ({
	style: 'single',
	sizeEighthPoints: eighthPoints(size),
	color: 'FF0000',
});

describe('a double rule as a row edge (2228)', () => {
	it('draws its floored bands and reserves its nominal 3 x sz / 8 pt', () => {
		const side = double(12);
		const edge = border(side, undefined, true, true)!;
		// sz 12: bands of floor(12.5) x 0.12 pt = 1.44 pt, 4.32 pt in all; nominal 4.5 pt.
		expect(edge.widthPx / PT).toBeCloseTo(4.32, 9);
		expect(edge.reservePx! / PT).toBeCloseTo(4.5, 9);
		// A vertical edge, and a rule whose bands already add up to its nominal width, reserve none.
		expect(border(side, undefined, true)?.reservePx).toBeUndefined();
		expect(border(double(24), undefined, true, true)?.reservePx).toBeUndefined();
		expect(border(single(35), undefined, true, true)?.reservePx).toBeUndefined();
	});

	// Two stacked one-cell rows sharing an edge: the upper's bottom double against the lower's top
	// single. The winner is decided on the drawn bands, as before rows reserved the nominal width.
	const shared = (singleSize: number) => {
		const table: Table = {
			type: 'table',
			id: 'table',
			grid: [twips(3000)],
			layout: 'fixed',
			rowProperties: [{ heightTwips: twips(400) }, { heightTwips: twips(400) }],
			rows: [
				[{ paragraphs: [paragraph('upper')], borders: { bottom: double(12) } }],
				[{ paragraphs: [paragraph('lower')], borders: { top: single(singleSize) } }],
			],
		};
		const result = layoutDocumentModel(
			{ ...createDocument(), blocks: [table, paragraph('after')] },
			measurer,
		);
		const box = result.pages[0]?.columns[0]?.blocks[0];
		if (box?.kind !== 'table') throw new Error('Expected a table');
		const [upper, lower] = box.rows.map((row) => row.geometry![0]!);
		return { upper: upper!.borders, lower: lower!.borders, rows: box.rows };
	};

	it('keeps a 4.375 pt single over a double of 4.32 pt bands, though its nominal is 4.5 pt', () => {
		const { upper, lower, rows } = shared(35);
		expect(upper?.bottom?.style).toBe('solid');
		expect(lower?.top?.style).toBe('solid');
		expect(lower?.top?.reservePx).toBeUndefined();
		// The lower row reserves the single's own width above its text.
		expect(rows[1]!.heightPx / PT).toBeCloseTo(24.375, 5);
	});

	it('keeps a double of 4.32 pt bands over a 4.25 pt single, and reserves its nominal width', () => {
		const { upper, lower, rows } = shared(34);
		expect(rows[1]!.heightPx / PT).toBeCloseTo(24.5, 5);
		expect(upper?.bottom?.style).toBe('double');
		expect(lower?.top).toBe(upper?.bottom);
		expect(lower!.top!.widthPx / PT).toBeCloseTo(4.32, 9);
		expect(lower!.top!.reservePx! / PT).toBeCloseTo(4.5, 9);
	});
});
