import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createEstimatedMeasurer } from '../pdf-export/font-measurer';
import { layoutDocumentModel } from './index';

// Issue #442: four justified Arial 12 pt paragraphs, `Lorem ipsum dolor sit amet `, a tab to the
// default stop at 247.85 pt, then text whose lead word grows (1, 9, 10 and 3 `i`). Word adjusts
// only the spaces after the tab: the text before it keeps its natural spacing, the text after it
// starts at the stop, and only those spaces are squeezed to keep a last word. The expected values
// are Word 16's PDF of the reporter's files (A4, 2.5 cm margins, so the text starts at 70.85 pt).

/** Each paragraph's first line: its words and where each starts on the page (pt). */
async function firstLines(name: string): Promise<{ text: string; xPt: number }[][]> {
	const { model } = await loadDocx(
		await readFile(new URL(`./fixtures/word-layout-reports/${name}.docx`, import.meta.url)),
	);
	return layoutDocumentModel(model, createEstimatedMeasurer()).pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph'
					? [
							(block.lines[0]?.fragments ?? [])
								.filter((fragment) => fragment.text.trim())
								.map((fragment) => ({
									text: fragment.text,
									xPt: (page.marginLeftPx + column.xPx + (block.xPx ?? 0) + fragment.xPx) * 0.75,
								})),
						]
					: [],
			),
		),
	);
}

const at = (line: { text: string; xPt: number }[], word: string) =>
	line.find(({ text }) => text === word)?.xPt ?? Number.NaN;

describe('a justified line with a tab adjusts only the spaces after it (#442)', () => {
	it("breaks the first lines where Word does: the squeeze counts only the tab's spaces", async () => {
		const lines = await firstLines('issue-442-justified-line-with-tab');
		expect(lines.map((line) => line.at(-1)?.text)).toEqual([
			'temp',
			'iiiiiiiii',
			'iiiiiiiiii',
			'iii',
		]);
	});

	it('keeps the text before the tab at its natural spacing and starts the text after at the stop', async () => {
		for (const line of await firstLines('issue-442-justified-line-with-tab')) {
			expect(at(line, 'ipsum')).toBeCloseTo(108.2, 0);
			expect(Math.abs(at(line, 'amet') - 188.82)).toBeLessThan(0.15);
			expect(Math.abs(at(line, 'consectetur') - 247.85)).toBeLessThan(0.15);
		}
	});

	it("stretches the spaces after the tab to Word's positions", async () => {
		const lines = await firstLines('issue-442-justified-line-with-tab');
		// Word: `adipiscing` and the last word of each first line.
		const word = [
			[315.34, 497.56],
			[317.14, 500.34],
			[316.78, 497.57],
			[319.9, 516.4],
		];
		lines.forEach((line, index) => {
			expect(Math.abs(at(line, 'adipiscing') - word[index]![0]!)).toBeLessThan(0.2);
			expect(Math.abs(line.at(-1)!.xPt - word[index]![1]!)).toBeLessThan(0.25);
		});
	});

	it('breaks the same text without the tab as Word does', async () => {
		const lines = await firstLines('issue-442-justified-line-without-tab-control');
		expect(lines.map((line) => line.at(-1)?.text)).toEqual([
			'incididunt',
			'temp',
			'temp',
			'tempora',
		]);
	});
});
