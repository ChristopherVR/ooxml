import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createEstimatedMeasurer } from '../pdf-export/font-measurer';
import { layoutDocumentModel } from './index';

// Text after a decimal or centre tab whose aligned end would pass the right margin is moved left
// to end at the margin (Word 16 does it left-aligned and justified alike, and the spaces keep
// their natural width), while it still clears the text before the tab. Six Arial 12 pt paragraphs
// on A4 with 2.5 cm margins (text from 70.85 pt, ending at 524.45 pt); the expected x are Word's PDF.

async function paragraphs(): Promise<{ lines: number; words: Map<string, number> }[]> {
	const { model } = await loadDocx(
		await readFile(
			new URL(
				'./fixtures/word-layout-reports/issue-442-aligned-tab-overflow.docx',
				import.meta.url,
			),
		),
	);
	return layoutDocumentModel(model, createEstimatedMeasurer()).pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph'
					? [
							{
								lines: block.lines.length,
								words: new Map(
									block.lines.flatMap((line) =>
										line.fragments
											.filter((fragment) => fragment.text.trim())
											.map((fragment): [string, number] => [
												fragment.text,
												(page.marginLeftPx + column.xPx + (block.xPx ?? 0) + fragment.xPx) * 0.75,
											]),
									),
								),
							},
						]
					: [],
			),
		),
	);
}

// Word: the first word after the tab (`12.5` or `aliqua`) and the last word of the line.
const word = [
	{ first: ['12.5', 121.46], last: ['veniam', 485.52] },
	{ first: ['12.5', 121.46], last: ['veniam', 485.52] },
	{ first: ['12.5', 188.93], last: ['tempor', 486.9] },
	{ first: ['aliqua', 148.1], last: ['veniam', 485.46] },
	{ first: ['aliqua', 148.1], last: ['veniam', 485.46] },
	// Control: the whole text fits at the stop, so it stays aligned there.
	{ first: ['12.5', 207.41], last: ['magna', 377.44] },
] as const;

describe('text after a centre or decimal tab that would pass the right margin', () => {
	it('stays on the tab line, moved left to end at the margin, as in Word', async () => {
		const found = await paragraphs();
		expect(found).toHaveLength(word.length);
		for (const [index, expected] of word.entries()) {
			const paragraph = found[index]!;
			expect(paragraph.lines, `paragraph ${index + 1} lines`).toBe(1);
			for (const [text, x] of [expected.first, expected.last])
				expect(
					Math.abs((paragraph.words.get(text) ?? Number.NaN) - x),
					`${text} in ${index + 1}`,
				).toBeLessThan(0.5);
		}
	});
});
