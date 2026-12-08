import { describe, expect, it } from 'vitest';
import { layoutDocumentIncremental, type IncrementalMemory } from './incremental-layout';
import type { LayoutDocumentInput, LayoutParagraph } from './input';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';
import { firstChangedExclusionPage, lineBoxesFor } from './wrap';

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

// Keep the convergence-only cases independent of physical page-edge placement.
function marginFigure(
	id: string,
	lines: number,
	offsetYPx: number,
	heightPx: number,
): LayoutParagraph {
	const block = figure(id, lines, offsetYPx - page.marginTopPx, heightPx);
	return {
		...block,
		floats: block.floats?.map((float) => ({ ...float, relativeFromV: 'margin' })) ?? [],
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
	function chainedMigrations(preamble = false): LayoutDocumentInput {
		const blocks = [
			marginFigure('intro', 5, 77, 62),
			marginFigure('step-one', 5, 81, 93),
			marginFigure('step-two', 5, 142, 135),
			marginFigure('step-three', 3, 75, 86),
			{ ...paragraph('section-start', 3), pageBreakBefore: true },
			marginFigure('first-screenshot', 5, 194, 128),
			marginFigure('second-screenshot', 5, 183, 78),
			paragraph('instructions', 2),
			marginFigure('third-screenshot', 3, 32, 130),
			marginFigure('fourth-screenshot', 3, 131, 45),
		];
		return {
			sections: preamble
				? [
						{ page, blocks: [paragraph('preamble', 2)] },
						{ page, blocks, break: 'nextPage' },
					]
				: [{ page, blocks }],
		};
	}

	function expectSettledMigrations({ pages }: ReturnType<typeof layoutDocument>, preamble = false) {
		expect(pages).toHaveLength(preamble ? 9 : 8);
		expect(
			pages.slice(-3).map((item) => ({
				pictures: item.floats?.map((float) => float.blockId),
				text: item.columns.flatMap((column) => column.blocks.map((block) => block.blockId)),
			})),
		).toEqual([
			{ pictures: ['second-screenshot'], text: ['second-screenshot', 'instructions'] },
			{ pictures: ['third-screenshot'], text: ['third-screenshot'] },
			{ pictures: ['fourth-screenshot'], text: ['fourth-screenshot'] },
		]);
	}

	it('lets chained page migrations settle before exporting', () => {
		expectSettledMigrations(layoutDocument(chainedMigrations(), measurer));
	});

	it('settles the same chain after reusing an earlier section', () => {
		const memory: IncrementalMemory = {};
		const input = chainedMigrations(true);
		const initial = layoutDocumentIncremental(input, measurer, memory);
		const section = input.sections[1]!;
		section.blocks = section.blocks.map((block) =>
			block.id === 'instructions'
				? { ...paragraph('instructions', 2), runs: [{ text: 'edit\nline' }] }
				: block,
		);
		const updated = layoutDocumentIncremental(input, measurer, memory);
		expectSettledMigrations(updated, true);
		expect(updated.pages[0]).toBe(initial.pages[0]);
	});
	it.each([
		['full', (input: LayoutDocumentInput) => layoutDocument(input, measurer)],
		['incremental', (input: LayoutDocumentInput) => layoutDocumentIncremental(input, measurer, {})],
	])('limits a late two-cycle to its oscillating picture (%s)', (_name, layout) => {
		const blocks = [
			marginFigure('intro', 3, 74, 85),
			paragraph('summary', 3),
			paragraph('body', 5),
			paragraph('transition', 2),
			marginFigure('first-shot', 5, 119, 84),
			marginFigure('second-shot', 1, 181, 140),
			paragraph('steps', 6),
			marginFigure('third-shot', 2, 89, 101),
			marginFigure('alternating-shot', 6, 174, 116),
		];
		const result = layout({ sections: [{ page, blocks, break: 'nextPage' }] });
		expect(result.pages).toHaveLength(6);
		expect(
			result.pages.slice(-4).map((item) => ({
				pictures: item.floats?.map((float) => float.blockId),
				text: item.columns.flatMap((column) => column.blocks.map((block) => block.blockId)),
			})),
		).toEqual([
			{ pictures: ['first-shot'], text: ['first-shot'] },
			{ pictures: ['second-shot'], text: ['second-shot', 'steps'] },
			{ pictures: ['third-shot'], text: ['third-shot'] },
			{ pictures: ['alternating-shot'], text: ['alternating-shot'] },
		]);
	});

	it('reflows identical rectangles when their anchor ownership changes the before spacing', () => {
		const own = {
			xPx: 0,
			yPx: 25,
			widthPx: 100,
			heightPx: 30,
			topAndBottom: true,
			anchorParagraphId: 'own',
		};
		const preceding = { ...own, anchorParagraphId: 'previous' };
		const spacing = { id: 'own', beforePx: 15 };
		expect(lineBoxesFor([own], 20, 0, 300, undefined, spacing)(0, 20, true).gapBeforePx).toBe(35);
		expect(lineBoxesFor([preceding], 20, 0, 300, undefined, spacing)(0, 20, true).gapBeforePx).toBe(
			50,
		);
		expect(firstChangedExclusionPage(new Map([[2, [own]]]), new Map([[2, [preceding]]]))).toBe(2);
	});
	it.each([
		['full', (input: LayoutDocumentInput) => layoutDocument(input, measurer)],
		['incremental', (input: LayoutDocumentInput) => layoutDocumentIncremental(input, measurer, {})],
	])('proves the final relocation of a nonrepeating wrap chain (%s)', (_name, layout) => {
		function anchored(
			id: string,
			lines: number,
			offset: number,
			height: number,
			{
				relativeFromV = 'page',
				sourceOffset = 1,
				pageBreakBefore = false,
			}: {
				relativeFromV?: 'page' | 'paragraph';
				sourceOffset?: number;
				pageBreakBefore?: boolean;
			} = {},
		): LayoutParagraph {
			const block = figure(id, lines, offset, height);
			return {
				...block,
				pageBreakBefore,
				floats: block.floats?.map((float) => ({ ...float, relativeFromV, sourceOffset })) ?? [],
			};
		}
		const blocks = [
			anchored('opening', 4, 127, 45, { relativeFromV: 'paragraph' }),
			anchored('lead-in', 4, 38, 62, { relativeFromV: 'paragraph' }),
			anchored('overview', 4, 51, 71),
			anchored('section-start', 1, 153, 102, { relativeFromV: 'paragraph', pageBreakBefore: true }),
			paragraph('section-text', 4),
			paragraph('section-end', 3),
			anchored('next-section', 2, 61, 81, { sourceOffset: 2, pageBreakBefore: true }),
			paragraph('instructions', 7),
			anchored('detail', 1, 73, 120, {
				relativeFromV: 'paragraph',
				sourceOffset: 2,
				pageBreakBefore: true,
			}),
			anchored('detail-example', 4, 148, 37),
			paragraph('details-end', 3),
			anchored('final-section', 5, 39, 119, { pageBreakBefore: true }),
			anchored('final-example', 5, 185, 85),
		];
		const { pages } = layout({ sections: [{ page, blocks, break: 'nextPage' }] });
		expect(pages).toHaveLength(10);
		const ids = (index: number) =>
			pages[index]?.columns.flatMap((column) => column.blocks.map((block) => block.blockId));
		expect(ids(3)).toEqual(['section-end']);
		expect(ids(7)).toEqual(['detail-example', 'details-end']);
		expect(ids(9)).toEqual(['final-section', 'final-example']);
		expect(pages[9]?.floats?.map((float) => float.blockId)).toEqual(['final-example']);
	});
});
