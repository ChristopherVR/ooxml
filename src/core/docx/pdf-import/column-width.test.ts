import { describe, expect, it } from 'vitest';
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
const span = (text: string, x: number, y: number, width: number): PdfTextSpan => ({
	text,
	x,
	y,
	width,
	fontSize: 10,
	font: FONT,
	color: '#000000',
	angle: 0,
	rise: 0,
});

describe('columns of unequal width', () => {
	it('runs the last column to the right margin, so a line of leader dots that fills it fits', () => {
		const labels = Array.from({ length: 10 }, (_, row) => `Item ${row + 1} label`);
		const spans = labels.flatMap((label, row) => [
			span(label, 70.8, 200 + row * 23.5, 100 + row * 3.5),
			span('.'.repeat(110), 212.6, 200 + row * 23.5, 303.6),
		]);
		const { lines } = pageLines(0, spans);
		const { layouts } = pageFlow({ lines, pictures: [] }, { left: 70.8, right: 524.2 }, 10);
		const layout = layouts.find((entry) => entry?.widths);
		expect(layout?.count).toBe(2);
		const [first, last] = layout!.widths!;
		expect(70.8 + first! + layout!.space + last!).toBeCloseTo(524.2 + 1, 0);
		expect(last!).toBeGreaterThan(303.6 + 5);
	});
});
