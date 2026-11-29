import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createEstimatedMeasurer } from '../pdf-export/font-measurer';
import { smallCapsRuns } from '../caps-display';
import { layoutDocumentModel, type TextMeasurer } from './index';

// The estimated Arial metrics, with small caps measured piece by piece as the canvas measurer does.
function smallCapsMeasurer(): TextMeasurer {
	const base = createEstimatedMeasurer();
	return {
		...base,
		widthOf: (text, font) =>
			font.smallCaps
				? smallCapsRuns(text, font.sizePx).reduce(
						(sum, run) =>
							sum + base.widthOf(run.text, { ...font, sizePx: run.sizePx, smallCaps: false }),
						0,
					)
				: base.widthOf(text, font),
	};
}

// Small caps combined with horizontal scaling (`w:w` 50, 100, 150 and 200 %) on Arial 11 pt:
// Word 16's PDF of the same four paragraphs breaks them into 1, 2, 3 and 4 lines, and the last
// word of each line starts where the list below says (pt from the page's left edge).

const wordLastStarts = [
	[440.93],
	[444.99, 395.33],
	[477.24, 437.14, 313.47],
	[362.18, 385.86, 395.78, 323.9],
];

describe('small caps with horizontal scaling', () => {
	it("breaks and places the lines as Word's PDF does", async () => {
		const { model } = await loadDocx(
			await readFile(
				new URL('./fixtures/word-layout-reports/issue-450-small-caps-scale.docx', import.meta.url),
			),
		);
		const paragraphs = layoutDocumentModel(model, smallCapsMeasurer()).pages.flatMap((page) =>
			page.columns.flatMap((column) =>
				column.blocks.flatMap((block) =>
					block.kind === 'paragraph'
						? [
								block.lines.map((line) => {
									const words = line.fragments.filter((fragment) => fragment.text.trim());
									const last = words.at(-1)!;
									return (page.marginLeftPx + column.xPx + (block.xPx ?? 0) + last.xPx) * 0.75;
								}),
							]
						: [],
				),
			),
		);
		expect(paragraphs.map((lines) => lines.length)).toEqual(
			wordLastStarts.map((lines) => lines.length),
		);
		for (const [index, expected] of wordLastStarts.entries())
			for (const [line, x] of expected.entries())
				expect(
					Math.abs(paragraphs[index]![line]! - x),
					`paragraph ${index + 1} line ${line + 1}`,
				).toBeLessThan(0.8);
	});
});
