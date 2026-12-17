import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from './measure';
import { layoutDocumentModel } from './layout';

const fixture = (name: string) =>
	new URL(`./fixtures/anchored-box-bottom-margin/${name}`, import.meta.url);

interface Rect {
	page: number;
	top: number;
	bottom: number;
}
interface Evidence {
	page: { height: number; marginBottom: number };
	cases: Record<string, { pages: number; anchor: { page: number }; box1: Rect; box2?: Rect }>;
}

// Courier New 11 pt lines are 12.48 pt apart in Word's PDF of these documents.
const measurer = createFakeMeasurer({ lineHeightFactor: 12.48 / 11 });

// Word 16, compatibility mode 15 (scripts/docx-word-anchor-bottom-probe.ps1): one or two wide text
// boxes positioned from their paragraph far enough down to pass the bottom margin.
describe('wrapping boxes raised to the bottom margin, as Word lays them out', async () => {
	const evidence = JSON.parse(await readFile(fixture('word-positions.json'), 'utf8')) as Evidence;
	const marginPt = evidence.page.height - evidence.page.marginBottom;
	it.each(Object.keys(evidence.cases))('matches Word in the %s case', async (name) => {
		const reference = evidence.cases[name]!;
		const loaded = await loadDocx(new Uint8Array(await readFile(fixture(`${name}.docx`))));
		const { pages } = layoutDocumentModel(loaded.model, measurer);
		expect(pages).toHaveLength(reference.pages);
		const anchorPage = pages.findIndex((page) =>
			page.columns.some((column) =>
				column.blocks.some(
					(block) =>
						block.kind === 'paragraph' &&
						block.lines.some((line) => line.fragments.some((part) => part.text === 'anchor')),
				),
			),
		);
		expect(anchorPage + 1).toBe(reference.anchor.page);
		const boxes = pages.flatMap((page) =>
			(page.floats ?? []).map((box) => ({
				page: page.index + 1,
				top: box.yPx * 0.75,
				bottom: (box.yPx + box.heightPx) * 0.75,
			})),
		);
		const expected = [reference.box1, ...(reference.box2 ? [reference.box2] : [])];
		expect(boxes).toHaveLength(expected.length);
		expected.forEach((rect, index) => {
			const box = boxes[index]!;
			expect(box.page).toBe(rect.page);
			expect(box.top).toBeCloseTo(rect.top, 0);
			expect(box.bottom).toBeCloseTo(rect.bottom, 0);
		});
		// No box ends below the bottom margin unless its anchor moved with it.
		for (const box of boxes) {
			expect(box.page).toBe(anchorPage + 1);
			expect(box.bottom).toBeLessThanOrEqual(marginPt + 0.05);
		}
	});
});
