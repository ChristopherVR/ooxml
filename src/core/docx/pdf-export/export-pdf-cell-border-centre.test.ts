import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { exportDocxPdf } from './export-pdf';

const fixture = (name: string) =>
	new URL(`../__fixtures__/table-word-layout/${name}.docx`, import.meta.url);

/** The rectangles painted in the fixture's blue (`0 0 1 rg`), in layout pixels. */
async function blueRects(name: string): Promise<number[][]> {
	const { model } = await loadDocx(new Uint8Array(readFileSync(fixture(name))));
	const { bytes } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
	const raw = Buffer.from(bytes).toString('latin1');
	const rects: number[][] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (!/\/Filter \/FlateDecode/.test(match[1]!) || /\/Subtype \/Image/.test(match[1]!)) continue;
		const lines = inflateSync(bytes.subarray(start, start + length))
			.toString('latin1')
			.split('\n');
		lines.forEach((line, index) => {
			if (line === '0 0 1 rg' && lines[index + 1]?.endsWith(' re'))
				rects.push(lines[index + 1]!.split(' ').slice(0, 4).map(Number));
		});
	}
	return rects;
}

describe('vertical cell borders in the PDF', () => {
	it('s23: centres a double inside border a quarter point right of its gridline, as Word', async () => {
		// Word draws the 1.5 pt double over 159.86-164.18 pt around the 162 pt gridline (216 px).
		const rects = await blueRects('s23-cell-vs-table-insidev');
		const left = Math.min(...rects.map(([x]) => x!));
		const right = Math.max(...rects.map(([x, , width]) => x! + width!));
		expect((left + right) / 2).toBeCloseTo(216.32, 1);
	});
});
