import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { exportDocxPdf } from './export-pdf';

const fixture = (name: string) =>
	new URL(`../__fixtures__/table-word-layout/${name}.docx`, import.meta.url);

/** The rectangles painted in the fixtures' orange cell shading (FFC000), as `[x, y, w, h]`. */
async function orangeRects(name: string): Promise<number[][]> {
	const { model } = await loadDocx(new Uint8Array(readFileSync(fixture(name))));
	const { bytes } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
	const raw = Buffer.from(bytes).toString('latin1');
	const rects: number[][] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (!/\/Filter \/FlateDecode/.test(match[1]!) || /\/Subtype \/Image/.test(match[1]!)) continue;
		let orange = false;
		for (const line of inflateSync(bytes.subarray(start, start + length))
			.toString('latin1')
			.split('\n')) {
			const colour = /^([\d.]+) ([\d.]+) ([\d.]+) rg$/.exec(line);
			if (colour)
				orange =
					Math.abs(Number(colour[1]) - 1) < 0.01 &&
					Math.abs(Number(colour[2]) - 0.75) < 0.01 &&
					Number(colour[3]) < 0.01;
			else if (orange && line.endsWith(' re')) rects.push(line.split(' ').slice(0, 4).map(Number));
		}
	}
	return rects;
}

// Word 16 paints a shaded cell's interior and again behind each of its lines; in the rows a
// vertical merge covers below its first it paints no line, and a rotated line's strip runs down
// the whole merged cell (`__fixtures__/table-word-layout/generate.py`, x01 and x03).
describe('line shading in merged and rotated cells', () => {
	// The merged cell's content edge: the 156 pt column plus the 108-twip margin, in points.
	const contentX = 72 + 156 + 5.4;

	it('x01: paints no line in the row a vertical merge covers', async () => {
		const lines = (await orangeRects('x01-shade-bordered')).filter(
			([x]) => Math.abs(x! - contentX) < 0.6,
		);
		expect(lines).toHaveLength(1);
	});

	it('x03: runs a rotated line down the whole merged cell', async () => {
		const [strip, ...rest] = (await orangeRects('x03-shade-rotated')).filter(
			([x]) => Math.abs(x! - contentX) < 0.6,
		);
		expect(rest).toHaveLength(0);
		// One line wide and two rows (two line heights) high.
		expect(strip![3]! / strip![2]!).toBeGreaterThan(1.8);
	});
});
