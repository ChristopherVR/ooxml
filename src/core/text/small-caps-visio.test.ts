import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseTrueType } from './truetype/parse';
import { visioSmallCapsRuns } from './small-caps';

// Visio 16 (COM, `TEXTWIDTH(TheText)` of a shape with zero margins, less the advance of the
// paragraph mark, a space): Arial with `Char.Style` bit 8 set, in points. Recorded 2026-11-29 in
// `scripts/office/visio/record-visio-small-caps.ps1`.
const VISIO_TEXTWIDTH: [text: string, size: number, width: number][] = [
	['ab cd', 12, 33.34],
	['Hello World', 12, 77.88],
	['abcdefghij', 12, 64.14],
	['ABC def', 12, 50.55],
	['a1b2 c3.d,e', 12, 66.44],
	['ab cd', 20, 55.57],
	['Hello World', 20, 129.8],
	['abcdefghij', 20, 106.9],
	['a1b2 c3.d,e', 20, 110.72],
	['ab cd', 36, 100.02],
	['Hello World', 36, 233.64],
	['abcdefghij', 5, 26.73],
	['abcdefghij', 13.5, 72.16],
	['abcdefghij', 17, 90.87],
];

// Liberation Sans has Arial's advances.
const font = parseTrueType(
	new Uint8Array(
		readFileSync(
			new URL(
				'../docx/pdf-export/__fixtures__/fonts/LiberationSans-Regular.subset.ttf',
				import.meta.url,
			),
		),
	),
)!;
const advance = (char: string, size: number) =>
	(font.advance(font.glyphFor(char.codePointAt(0)!)) / font.unitsPerEm) * size;

describe('Visio small caps (Char.Style bit 8)', () => {
	it('reduces lowercase letters to 0.8 and nothing else, as capitals', () => {
		expect(
			visioSmallCapsRuns('Ab cD1.e', 20).map(({ text, sizePx, small }) => [text, sizePx, small]),
		).toEqual([
			['A', 20, false],
			['B', 16, true],
			[' ', 20, false],
			['C', 16, true],
			['D1.', 20, false],
			['E', 16, true],
		]);
	});

	it("adds up to Visio's TEXTWIDTH, with no rounding of the reduced size", () => {
		for (const [text, size, width] of VISIO_TEXTWIDTH) {
			const sum = visioSmallCapsRuns(text, size).reduce(
				(total, run) =>
					total + [...run.text].reduce((letters, char) => letters + advance(char, run.sizePx), 0),
				0,
			);
			// TEXTWIDTH includes the paragraph mark, a space at the full size.
			expect(sum + advance(' ', size)).toBeCloseTo(width, 1);
		}
	});
});
