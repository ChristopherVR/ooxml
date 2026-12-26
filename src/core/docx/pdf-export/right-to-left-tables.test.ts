import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { courier, layOutCase, wordTableCases } from '../test-support/word-tables';
import { exportDocxPdf } from './index';

const cases = wordTableCases(
	new URL('../__fixtures__/table-right-to-left/word-tables.json', import.meta.url),
);

/** The upright lines of the first page, each colour and place once, from left to right. */
async function uprightLines(name: string): Promise<[string, number][]> {
	const { model } = await layOutCase(cases[name]!);
	const pdf = await openPdf((await exportDocxPdf(model, { measurer: courier })).bytes);
	const found: [string, number][] = [];
	for (const { color, lineWidth, stroked, x0, y0, x1, y1 } of (await pdf.page(0)).rules) {
		const hex = color.replace('#', '').toUpperCase();
		// The corners of the level lines are upright too.
		if (x1 - x0 >= y1 - y0 || !/^(00FF00|FF00FF|00FFFF|000000)$/.test(hex)) continue;
		const at = x0 - (stroked ? lineWidth / 2 : 0);
		if (!found.some(([other, x]) => other === hex && Math.abs(x - at) < 0.6)) found.push([hex, at]);
	}
	return found.sort((a, b) => a[1] - b[1]);
}

describe('PDF export of right-to-left tables', () => {
	it.each(['plain', 'cellb', 'indent', 'jc-right', 'jc-center', 'merged', 'spaced', 'm14'])(
		'%s has the upright lines of the PDF that Word exports',
		async (name) => {
			const lines = await uprightLines(name);
			const word: [string, number][] = [];
			for (const [color, , x] of cases[name]!.pages![0]!.lines)
				if (!word.some(([other, at]) => other === color && Math.abs(at - x) < 0.6))
					word.push([color, x]);
			word.sort((a, b) => a[1] - b[1]);
			expect(lines.map(([color]) => color)).toEqual(word.map(([color]) => color));
			for (const [index, [, x]] of word.entries()) expect(lines[index]![1]).toBeCloseTo(x, 0);
		},
	);
});
