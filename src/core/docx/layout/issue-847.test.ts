import { describe, expect, it } from 'vitest';
import { layoutDocumentIncremental, type IncrementalMemory } from './incremental-layout';
import type { LayoutDocumentInput, LayoutParagraph } from './input';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';

const page = {
	widthPx: 500,
	heightPx: 250,
	marginTopPx: 20,
	marginRightPx: 20,
	marginBottomPx: 20,
	marginLeftPx: 20,
};
const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };

function paragraph(id: string, lines: number): LayoutParagraph {
	return { kind: 'paragraph', id, runs: [{ text: Array(lines).fill('line').join('\n') }] };
}

function figure(id: string, lines: number, offsetYPx: number, heightPx: number): LayoutParagraph {
	return {
		...paragraph(id, lines),
		floats: [
			{
				partName: 'word/media/photo.png',
				contentType: 'image/png',
				widthPx: 100,
				heightPx,
				wrap: 'topAndBottom',
				relativeFromV: 'page',
				offsetYPx,
				sourceOffset: 1,
			},
		],
	};
}

function document(preamble: boolean): LayoutDocumentInput {
	const blocks = [
		figure('first-figure', 3, 80, 110),
		paragraph('filler', 5),
		{ ...figure('second-figure', 1, 50, 70), pageBreakBefore: true },
		paragraph('between-figures', 3),
		figure('last-figure', 3, 150, 120),
	];
	return {
		sections: preamble
			? [
					{ page, blocks: [paragraph('preamble', 2)] },
					{ page, blocks, break: 'nextPage' },
				]
			: [{ page, blocks, break: 'nextPage' }],
	};
}

function assertLastTwoPages(
	{ pages }: ReturnType<typeof layoutDocument>,
	expectedPageCount: number,
) {
	expect(pages).toHaveLength(expectedPageCount);
	const textPage = pages.at(-2)!;
	const finalPage = pages.at(-1)!;
	// The last picture has moved to the last page. Its old wrap must not push the
	// paragraph before its anchor off the preceding page too.
	expect(textPage.columns.flatMap((column) => column.blocks.map((block) => block.blockId))).toEqual(
		['second-figure', 'between-figures'],
	);
	expect(textPage.floats?.map((item) => item.blockId)).toEqual(['second-figure']);
	expect(
		finalPage.columns.flatMap((column) => column.blocks.map((block) => block.blockId)),
	).toEqual(['last-figure']);
	expect(finalPage.floats?.map((item) => item.blockId)).toEqual(['last-figure']);
}

describe('page migrations during picture wrap reconciliation (#847)', () => {
	it('does not wrap text around a figure no longer on that page', () => {
		assertLastTwoPages(layoutDocument(document(false), measurer), 4);
	});

	it('retains the same pagination when reusing a preceding section', () => {
		const memory: IncrementalMemory = {};
		const input = document(true);
		const initial = layoutDocumentIncremental(input, measurer, memory);
		assertLastTwoPages(initial, 5);
		expect(memory.last).toBeDefined();
		input.sections[1]!.blocks = [...input.sections[1]!.blocks];
		input.sections[1]!.blocks[0] = {
			...figure('first-figure', 3, 80, 110),
			runs: [{ text: 'edit\nedit\nedit' }],
		};
		const updated = layoutDocumentIncremental(input, measurer, memory);
		assertLastTwoPages(updated, 5);
		expect(updated.pages[0]).toBe(initial.pages[0]);
	});
});
