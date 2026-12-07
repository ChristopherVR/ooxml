// @vitest-environment node
import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from '../layout/index';
import { exportDocxPdf } from './index';
import { createFontFileMeasurer } from './font-measurer';
import { referenceFonts } from './__fixtures__/word-reference/reference';

const docx = (name: string) =>
	readFileSync(new URL(`../layout/fixtures/word-layout-reports/${name}.docx`, import.meta.url));

function content(bytes: Uint8Array): string {
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (/\/Filter \/FlateDecode/.test(match[1]!) && !/\/Subtype|\/Length1/.test(match[1]!))
			streams.push(inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	return streams.join('\n');
}

/** Small caps of 11 pt Arial and Times New Roman (#450), against Word 16's PDF of the same file. */
describe('small caps at the size Word draws them (#450)', async () => {
	const { model } = await loadDocx(new Uint8Array(docx('issue-450-small-caps')));
	const measurer = createFontFileMeasurer(referenceFonts());
	const { pages } = layoutDocumentModel(model, measurer);
	const paragraphs = pages[0]!.columns[0]!.blocks.flatMap((block) =>
		block.kind === 'paragraph' && block.lines.length > 1 ? [block] : [],
	);

	it("breaks the lines as Word does and fills each as wide as Word's (within 0.3 pt)", () => {
		const texts = paragraphs.map((paragraph) =>
			paragraph.lines.map((line) => line.fragments.map((fragment) => fragment.text).join('')),
		);
		expect(texts.map((lines) => lines.length)).toEqual([4, 4]);
		expect(texts.map((lines) => lines.map((text) => text.trimEnd().split(' ').at(-1)))).toEqual([
			['tempor', 'nostrud', 'irure', 'pariatur'],
			['incididunt', 'exercitation', 'in', 'pariatur'],
		]);
		// The width of each line's letters in Word 16's PDF (pt): Arial, then Times New Roman.
		const word = [
			[410.98, 422.94, 447.49, 450.63],
			[451.4, 435.06, 416.72, 396.35],
		];
		paragraphs.forEach((paragraph, index) => {
			const family = index === 0 ? 'Arial' : 'Times New Roman';
			paragraph.lines.forEach((line, row) => {
				const text = line.fragments
					.map((fragment) => fragment.text)
					.join('')
					.trimEnd();
				const widthPt =
					measurer.widthOf(text, { family, sizePx: (11 * 96) / 72, smallCaps: true }) * 0.75;
				expect(Math.abs(widthPt - word[index]![row]!)).toBeLessThan(0.3);
			});
		});
	});

	it("draws the lowercase letters at 9 pt, not 8.8 pt, as Word's PDF does", async () => {
		const { bytes } = await exportDocxPdf(model, {
			fonts: referenceFonts(),
			now: new Date('2026-11-28T00:00:00Z'),
		});
		const sizes = new Set(
			[...content(bytes).matchAll(/\/[EF]\d+ ([\d.]+) Tf/g)].map((m) => Number(m[1]) * 0.75),
		);
		// Word draws every letter of this all-lowercase text at 9.0 pt.
		expect([...sizes].some((size) => Math.abs(size - 9) < 1e-4)).toBe(true);
		expect([...sizes].some((size) => Math.abs(size - 8.76) < 1e-4)).toBe(false);
	});

	it.each([
		['left', [70.824, 76.584, 92.664, 98.424]],
		['center', [276.89, 282.65, 298.73, 304.49]],
		['right', [482.98, 488.74, 504.82, 510.58]],
	] as const)(
		'puts mixed small caps on the shared Word device grid when aligned %s',
		async (align, word) => {
			const margin = 1417 / 15;
			const { bytes } = await exportDocxPdf(
				{
					blocks: [
						{
							type: 'paragraph',
							id: 'caps',
							align,
							runs: ['Xxxx', ' ', 'Xxxx'].map((text) => ({
								text,
								fontFamily: 'Carlito',
								fontSize: 11,
								smallCaps: true,
							})),
						},
					],
					page: {
						width: 11906 / 15,
						height: 16838 / 15,
						marginTop: margin,
						marginRight: margin,
						marginBottom: margin,
						marginLeft: margin,
					},
					warnings: [],
				},
				{ fonts: referenceFonts() },
			);
			const starts = [...content(bytes).matchAll(/1 0 0 -1 ([\d.]+) [\d.]+ Tm/g)].map(
				(m) => Number(m[1]) * 0.75,
			);
			expect(starts).toHaveLength(word.length + 1);
			word.forEach((x, i) => expect(starts[i]).toBeCloseTo(x, 3));
			// Each piece keeps its own width: none is stretched to the whole word's.
			const scales = [...content(bytes).matchAll(/([\d.]+) Tz/g)].map((m) => Number(m[1]));
			expect(scales.filter((scale) => Math.abs(scale - 100) > 1)).toEqual([]);
		},
	);
});
