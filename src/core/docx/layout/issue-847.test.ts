import { describe, expect, it } from 'vitest';
import { anchorReservationPasses } from './float-anchor-reservation';
import { layoutDocumentIncremental, type IncrementalMemory } from './incremental-layout';
import type { LayoutBlock, LayoutDocumentInput, LayoutFloat, LayoutParagraph } from './input';
import { layoutDocument } from './layout';
import type { TextMeasurer } from './measure';
import { layoutSections } from './page-flow';
import type { LayoutPageBox, LayoutTableBox } from './result';
import { firstChangedExclusionPage, lineBoxesFor, wrapExclusions } from './wrap';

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

function exhausted(first: boolean, preamble = false): LayoutDocumentInput {
	const rows: [string, number, number?, number?][] = first
		? [
				['f0', 1, 70, 66],
				['f1', 5, 178, 136],
				['f2', 5, 94, 112],
				['f3', 5, 90, 144],
				['f4', 3, 196, 46],
				['f5', 5, 112, 52],
				['f6', 3, 148, 122],
				['f7', 1, 68, 78],
				['f8', 5, 126, 42],
				['f9', 1, 96, 98],
				['f10', 3, 70, 82],
				['f11', 3, 156, 138],
			]
		: [
				['f0', 1, 104, 120],
				['f1', 3, 160, 40],
				['f2', 1, 184, 52],
				['f3', 5, 90, 74],
				['p4', 1],
				['f5', 5, 164, 134],
				['f6', 5, 66, 120],
				['f7', 5, 38, 68],
				['f8', 1, 194, 84],
				['p9', 5],
				['f10', 5, 30, 58],
				['f11', 5, 166, 40],
				['f12', 5, 110, 128],
				['p13', 3],
			];
	const blocks = rows.map(([id, lines, y, h]) => ({
		...(y === undefined || h === undefined ? paragraph(id, lines) : marginFigure(id, lines, y, h)),
		pageBreakBefore: id !== (first ? 'f9' : 'f6'),
	}));
	return {
		sections: preamble
			? [
					{ page, blocks: [paragraph('preamble', 2)] },
					{ page, blocks, break: 'nextPage' },
				]
			: [{ page, blocks }],
	};
}

function crossings({ pages }: ReturnType<typeof layoutDocument>): number {
	let count = 0;
	for (const page of pages)
		for (const column of page.columns)
			for (const block of column.blocks)
				if (block.kind === 'paragraph')
					for (const line of block.lines) {
						const top = page.marginTopPx + block.yPx + line.yPx;
						if (
							line.fragments.some((f) => f.text.trim()) &&
							page.floats?.some(
								(float) =>
									float.wrap === 'topAndBottom' &&
									top < float.yPx + float.heightPx - 1e-6 &&
									top + line.heightPx > float.yPx + 1e-6,
							)
						)
							count++;
					}
	return count;
}

it.each([
	{ first: true, anchor: 'f9', pages: 15 },
	{ first: false, anchor: 'f6', pages: 17 },
])(
	'reserves a fresh page for the one oscillating picture ($anchor)',
	({ first, anchor, pages }) => {
		const input = exhausted(first, true);
		const section = input.sections[1]!;
		const getAnchor = () => section.blocks.find((block) => block.id === anchor);
		const assertPlacement = (result: ReturnType<typeof layoutDocument>) => {
			expect(result.pages).toHaveLength(pages);
			expect(crossings(result)).toBe(0);
			const photo = result.pages.find((page) =>
				page.floats?.some((float) => float.blockId === anchor),
			);
			const text = result.pages.find((page) =>
				page.columns.some((column) => column.blocks.some((block) => block.blockId === anchor)),
			);
			expect(photo).toBeDefined();
			expect(photo).toBe(text);
		};
		const full = layoutDocument(input, measurer);
		assertPlacement(full);
		expect(getAnchor()).toMatchObject({ pageBreakBefore: false });

		const memory: IncrementalMemory = {};
		const initial = layoutDocumentIncremental(input, measurer, memory);
		assertPlacement(initial);
		expect(getAnchor()).toMatchObject({ pageBreakBefore: false });

		const preamble = initial.pages[0];
		const start = section.blocks[0];
		if (start?.kind !== 'paragraph') throw new Error('Missing opening paragraph');
		section.blocks = [{ ...start, runs: [{ text: 'edit' }] }, ...section.blocks.slice(1)];
		const edited = layoutDocumentIncremental(input, measurer, memory);
		assertPlacement(edited);
		expect(edited.pages[0]).toBe(preamble);
		expect(getAnchor()).toMatchObject({ pageBreakBefore: false });
	},
);
it('keeps wrapping in sync across repeated independent picture sequences', () => {
	const first = exhausted(true).sections[0]!;
	const second = exhausted(false).sections[0]!;
	const rename = (id: string) => 'second-' + id;
	const input: LayoutDocumentInput = {
		sections: [
			first,
			{
				...second,
				break: 'nextPage',
				blocks: second.blocks.map((block) => ({ ...block, id: rename(block.id) })),
			},
		],
	};
	const result = layoutDocument(input, measurer);
	expect(result.pages).toHaveLength(30);
	expect(crossings(result)).toBe(0);
	expect(result.pages.map((page) => page.sectionIndex)).toEqual([
		...Array(14).fill(0),
		...Array(16).fill(1),
	]);
	expect(
		result.pages.every(
			(page) => page.floats?.length || page.columns.some((column) => column.blocks.length),
		),
	).toBe(true);
	expect(input.sections[0]?.blocks.find((block) => block.id === 'f9')).toMatchObject({
		pageBreakBefore: false,
	});
	expect(input.sections[1]?.blocks.find((block) => block.id === 'second-f6')).toMatchObject({
		pageBreakBefore: false,
	});
	const incremental = layoutDocumentIncremental(input, measurer, {});
	const occupancy = (output: typeof result) =>
		output.pages.map((page) => page.floats?.map((float) => float.blockId) ?? []);
	expect(occupancy(result)).toEqual(occupancy(incremental));
});

it.each(['picture', 'caption'] as const)(
	'keeps a top-and-bottom %s with its picture when wrap retries exhaust',
	(kind) => {
		const input = exhausted(true);
		const section = input.sections[0]!;
		section.blocks = section.blocks.map((block) => {
			if (block.kind !== 'paragraph' || block.id !== 'f9') return block;
			const companion = marginFigure('f9', 1, 197, 27).floats?.[0];
			if (!companion) throw new Error('Missing companion drawing');
			const extra: LayoutFloat =
				kind === 'caption'
					? {
							...companion,
							partName: '',
							contentType: 'application/octet-stream',
							chart: {
								svg: '',
								label: 'Caption',
								shape: true,
								pageShape: {
									kind: 'rect',
									fill: 'none',
									stroke: 'none',
									strokeWidthPx: 0,
									strokeJoin: 'round',
								},
							},
							textBox: {
								blocks: [{ type: 'paragraph', id: 'caption', runs: [{ text: 'Caption' }] }],
							},
						}
					: companion;
			return { ...block, floats: [...(block.floats ?? []), { ...extra, index: 1 }] };
		});
		const full = layoutDocument(input, measurer);
		const incremental = layoutDocumentIncremental(input, measurer, {});
		for (const result of [full, incremental]) {
			expect(crossings(result)).toBe(0);
			expect(result.pages).toHaveLength(14);
			const anchorPage = result.pages.find((page) =>
				page.columns.some((column) => column.blocks.some((block) => block.blockId === 'f9')),
			);
			expect(anchorPage?.index).toBe(11);
			expect(
				anchorPage?.floats?.filter((float) => float.blockId === 'f9').map((float) => float.index),
			).toEqual([0, 1]);
		}
		expect(section.blocks.find((block) => block.id === 'f9')).toMatchObject({
			pageBreakBefore: false,
		});
	},
);

it('retains ordinary table rows when two sections reconcile their migrating pictures independently', () => {
	const first = exhausted(true).sections[0]!;
	const second = exhausted(false).sections[0]!;
	const blocks = second.blocks.map((block) => ({ ...block, id: 'table-section-' + block.id }));
	blocks.splice(4, 0, {
		kind: 'table',
		id: 'steps',
		rows: [1, 2].map((row) => ({
			cantSplit: true,
			cells: [1, 2].map((col) => ({ paragraphs: [paragraph(`step-${row}-${col}`, 1)] })),
		})),
	});
	const input: LayoutDocumentInput = {
		sections: [first, { ...second, blocks, break: 'nextPage' }],
	};
	const full = layoutDocument(input, measurer);
	const incremental = layoutDocumentIncremental(input, measurer, {});
	for (const result of [full, incremental]) {
		const table = result.pages
			.flatMap((page) => page.columns.flatMap((column) => column.blocks))
			.filter(
				(block): block is LayoutTableBox => block.kind === 'table' && block.blockId === 'steps',
			);
		expect(
			table.flatMap((block) =>
				block.rows.flatMap((row) => row.cells.flat().map((cell) => cell.blockId)),
			),
		).toEqual(['step-1-1', 'step-1-2', 'step-2-1', 'step-2-2']);
		expect(crossings(result)).toBe(0);
		expect(
			result.pages.every(
				(page) => page.floats?.length || page.columns.some((column) => column.blocks.length),
			),
		).toBe(true);
	}
	const plan = (output: typeof full) =>
		output.pages.map((page) => page.floats?.map((float) => float.blockId) ?? []);
	expect(plan(full)).toEqual(plan(incremental));
});

it('keeps the extra proof pass unavailable for sections without only ordinary in-flow tables', () => {
	const {
		sections: [first],
	} = exhausted(true);
	if (!first) throw new Error('Missing section');
	expect(anchorReservationPasses(first)).toBe(3);
	const simple = {
		kind: 'table',
		id: 'steps',
		rows: [{ cells: [{ paragraphs: [paragraph('cell', 1)] }] }],
	} satisfies LayoutBlock;
	expect(anchorReservationPasses({ ...first, blocks: [...first.blocks, simple] })).toBe(4);
	const nested = {
		...simple,
		id: 'nested',
		rows: [{ cells: [{ paragraphs: [paragraph('cell', 1)], blocks: [simple] }] }],
	};
	expect(anchorReservationPasses({ ...first, blocks: [...first.blocks, simple, nested] })).toBe(3);
});

describe('float passes that stop without settling (#888)', () => {
	// Every block but the one marked `false` starts a new page; `p` rows are plain paragraphs.
	const unsettled: [string, number, number?, number?, boolean?][] = [
		['f0', 1, 96, 68],
		['f1', 1, 124, 84],
		['f2', 1, 40, 120],
		['f3', 5, 38, 120],
		['f4', 5, 150, 68],
		['f5', 3, 146, 132],
		['f6', 1, 128, 84],
		['p7', 5],
		['f8', 5, 46, 76],
		['f9', 1, 74, 118, false],
		['f10', 5, 124, 64],
		['f11', 1, 148, 44],
	];
	function build(preamble: boolean): LayoutDocumentInput {
		const blocks = unsettled.map(([id, lines, y, h, newPage = true]) => ({
			...(y === undefined || h === undefined
				? paragraph(id, lines)
				: marginFigure(id, lines, y, h)),
			pageBreakBefore: newPage,
		}));
		return {
			sections: preamble
				? [
						{ page, blocks: [paragraph('preamble', 2)] },
						{ page, blocks, break: 'nextPage' },
					]
				: [{ page, blocks }],
		};
	}
	// The text of each page is laid out around exactly the pictures drawn on it: laying it out
	// again around them changes nothing.
	function selfConsistent(input: LayoutDocumentInput, result: ReturnType<typeof layoutDocument>) {
		const again = layoutSections(input, measurer, wrapExclusions(result.pages));
		const lines = ({ pages }: { pages: LayoutPageBox[] }) =>
			pages.map((sheet) =>
				sheet.columns.flatMap((column) =>
					column.blocks.map((block) =>
						block.kind === 'paragraph'
							? [block.blockId, block.yPx, ...block.lines.map((line) => line.yPx)]
							: [block.blockId],
					),
				),
			);
		expect(lines(again)).toEqual(lines(result));
	}
	function pictureAndAnchorPages(result: ReturnType<typeof layoutDocument>, id: string) {
		return {
			picture: result.pages.find((sheet) => sheet.floats?.some((float) => float.blockId === id))
				?.index,
			anchor: result.pages
				.filter((sheet) =>
					sheet.columns.some((column) => column.blocks.some((block) => block.blockId === id)),
				)
				.map((sheet) => sheet.index),
		};
	}

	it('keeps the picture that pushes its anchor away where the text left room for it', () => {
		const input = build(false);
		const full = layoutDocument(input, measurer);
		const incremental = layoutDocumentIncremental(input, measurer, {});
		for (const result of [full, incremental]) {
			expect(crossings(result)).toBe(0);
			selfConsistent(input, result);
			expect(result.pages).toHaveLength(13);
			// f9's picture pushes the end of f8 and its own line to the next page and stays.
			expect(pictureAndAnchorPages(result, 'f9')).toEqual({ picture: 9, anchor: [10] });
		}
	});

	it('settles the same way when an edit relays out a later section', () => {
		const input = build(true);
		const memory: IncrementalMemory = {};
		const initial = layoutDocumentIncremental(input, measurer, memory);
		const section = input.sections[1]!;
		const start = section.blocks[0];
		if (start?.kind !== 'paragraph') throw new Error('Missing opening paragraph');
		section.blocks = [{ ...start, runs: [{ text: 'edit' }] }, ...section.blocks.slice(1)];
		const edited = layoutDocumentIncremental(input, measurer, memory);
		expect(edited.pages[0]).toBe(initial.pages[0]);
		for (const result of [initial, edited, layoutDocument(input, measurer)]) {
			expect(crossings(result)).toBe(0);
			selfConsistent(input, result);
			expect(pictureAndAnchorPages(result, 'f9')).toEqual({ picture: 10, anchor: [11] });
		}
	});

	// The layouts of the issue now settle by reserving a page for their one oscillating anchor.
	it.each([true, false])('draws no text through the pictures of the issue (%s)', (first) => {
		const input = exhausted(first);
		const full = layoutDocument(input, measurer);
		const incremental = layoutDocumentIncremental(input, measurer, {});
		for (const result of [full, incremental]) expect(crossings(result)).toBe(0);
		const pictures = (result: typeof full) =>
			result.pages.map((sheet) => sheet.floats?.map((float) => float.blockId) ?? []);
		expect(pictures(incremental)).toEqual(pictures(full));
	});
});
