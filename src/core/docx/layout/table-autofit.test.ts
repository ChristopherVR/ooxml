import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx, signedTwips, twips, type Table } from '../index';
import { packProbe } from '../word-spacing-docs';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';
import type { LayoutTableBox } from './result';
import { AUTOFIT_SPAN_PREFERRED_NOTE, resolveTableAutofit } from './table-autofit';
import { layoutRow } from './table-layout';
import { paragraphRange } from './table-autofit-measure';
import type { LayoutTable } from './input';

const fixtures = new URL('../__fixtures__/table-autofit/', import.meta.url);
const recorded = JSON.parse(readFileSync(new URL('word-grids.json', fixtures), 'utf8')) as {
	cases: Record<string, { mode: number; grid: number[] }>;
};

/** Courier New, the fixtures' only font: every character advances 1229/2048 em. */
const courier: TextMeasurer = {
	widthOf: (text, font) =>
		[...text].filter((ch) => ch !== '\t' && ch !== '\n').length * font.sizePx * (1229 / 2048),
	lineHeightOf: (font) => font.sizePx * 1.1328,
};

async function laidOutTable(name: string) {
	const { model } = await loadDocx(new Uint8Array(readFileSync(new URL(`${name}.docx`, fixtures))));
	const table = model.blocks.find((block): block is Table => block.type === 'table')!;
	const result = layoutDocumentModel(model, courier);
	const box = result.pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;
	return { table, box };
}

describe('AutoFit table columns against the grids Word saved', () => {
	it.each(Object.entries(recorded.cases))('%s', async (name, { grid }) => {
		const { table, box } = await laidOutTable(name);
		const edges = grid.map((_, index) =>
			grid.slice(0, index).reduce((sum, width) => sum + width, 0),
		);
		for (const [rowIndex, row] of box.rows.entries()) {
			let start = 0;
			for (const [cellIndex, geometry] of (row.geometry ?? []).entries()) {
				const span = table.rows[rowIndex]![cellIndex]!.gridSpan ?? 1;
				const expectedX = edges[start]!;
				const expectedWidth = grid.slice(start, start + span).reduce((sum, w) => sum + w, 0);
				expect(
					Math.abs(geometry.xPx * 15 - expectedX),
					`row ${rowIndex} cell ${cellIndex} x`,
				).toBeLessThanOrEqual(1.01);
				expect(
					Math.abs(geometry.widthPx * 15 - expectedWidth),
					`row ${rowIndex} cell ${cellIndex} width`,
				).toBeLessThanOrEqual(1.01);
				start += span;
			}
		}
	});
});

it.each([
	['auto', 0, 13.2],
	['dxa', 600, 30.48],
] as const)('measures a nested %s width within an AutoFit parent', async (type, width, wordPt) => {
	const borders = ['top', 'left', 'bottom', 'right']
		.map((side) => `<w:${side} w:val="single" w:sz="4"/>`)
		.join('');
	const nested = `<w:tbl><w:tblPr><w:tblW w:type="${type}" w:w="${width}"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>
		<w:tblGrid><w:gridCol w:w="254"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="360"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>`;
	const body = `<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="264"/><w:tblCellMar><w:left w:type="dxa" w:w="0"/><w:right w:type="dxa" w:w="0"/></w:tblCellMar></w:tblPr>
		<w:tblGrid><w:gridCol w:w="264"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="264"/></w:tcPr>${nested}<w:p/></w:tc></w:tr></w:tbl>`;
	const { model } = await loadDocx(await packProbe(body, undefined, 15, false));
	const outer = layoutDocumentModel(model, courier).pages[0]!.columns[0]!.blocks[0];
	if (outer?.kind !== 'table') throw new Error('Expected the enclosing table');
	const frame = outer.rows[0]?.cellTables?.[0]?.[0];
	expect(Math.abs((frame?.widthPx ?? 0) * 0.75 - wordPt)).toBeLessThan(0.05);
});

it('preserves an inferred preferred column in a DOCX with a neighbouring 54-twip cell', async () => {
	const cell = (text: string, width: number, span = 1) =>
		`<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="${width}"/>${span === 1 ? '' : `<w:gridSpan w:val="${span}"/>`}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
	const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`;
	const grid = [4253, 2124, 3572, 54].map((width) => `<w:gridCol w:w="${width}"/>`).join('');
	const body = `<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="10003"/><w:tblCellMar><w:left w:type="dxa" w:w="0"/><w:right w:type="dxa" w:w="0"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid}</w:tblGrid>
		${row(cell('Heading', 4253), cell('Heading', 5750, 3))}
		${row(cell('', 4253), cell('', 5696, 2), cell('', 54))}
		${row(cell('Text', 4253), cell('Title', 2124), cell('Description of the expected results', 3626, 2))}
	</w:tbl>`;
	const section =
		'<w:sectPr><w:pgSz w:w="12000" w:h="16838"/><w:pgMar w:left="500" w:right="500"/></w:sectPr>';
	const { model } = await loadDocx(await packProbe(body, section, 14, false));
	const box = layoutDocumentModel(model, courier).pages[0]!.columns[0]!.blocks[0];
	if (box?.kind !== 'table') throw new Error('Expected the AutoFit table');
	expect(
		box.rows.map(({ geometry }) => geometry?.map(({ widthPx }) => Math.round(widthPx * 15))),
	).toEqual([
		[4253, 5750],
		[4253, 5696, 54],
		[4253, 2124, 3626],
	]);
});

describe('resolveTableAutofit', () => {
	const paragraph = (id: string, text: string) => ({
		kind: 'paragraph' as const,
		id,
		runs: [{ text, fontSizePt: 11 }],
	});
	const padding = { top: 0, right: 0, bottom: 0, left: 0 };
	it.each([
		['', false],
		['', true],
		['Item', true],
	] as const)(
		'sizes the first column containing %j with a list marker set to %s',
		(text, numbered) => {
			const label = {
				text: '1\t',
				fontSizePt: 10,
				synthetic: true,
				marker: { length: 1, alignment: 'left' as const },
			};
			const list = {
				...paragraph('label', text),
				indentLeftTwips: twips(500),
				hangingTwips: twips(500),
				runs: [...(numbered ? [label] : []), ...paragraph('text', text).runs],
			};
			const table: LayoutTable = {
				kind: 'table',
				id: 'numbered-cells',
				autofit: { columns: 2 },
				rows: [
					{
						cells: [
							{ paragraphs: [list], preferredWidthPx: 414 / 15 },
							{ paragraphs: [paragraph('right', 'Right cell')], preferredWidthPx: 2200 / 15 },
						],
					},
				],
			};
			const firstWidth = resolveTableAutofit(table, 648, courier).rows[0]?.cells[0]?.widthPx ?? 0;
			if (text) expect(firstWidth).toBeGreaterThan(414 / 15);
			else expect(firstWidth).toBeCloseTo(414 / 15, 5);
		},
	);
	const table = (texts: string[], autofit = true): LayoutTable => ({
		kind: 'table',
		id: 't',
		widthPx: 300,
		rows: [
			{
				cells: texts.map((text, index) => ({
					paragraphs: [paragraph(`p${index}`, text)],
					widthPx: 100,
					xPx: index * 100,
					padding,
				})),
			},
		],
		...(autofit ? { autofit: { columns: texts.length } } : {}),
	});

	it('sizes columns without a negative right indent', () => {
		const cell = (text: string, indentRightTwips?: number) => ({
			paragraphs: [
				{
					...paragraph(text, text),
					...(indentRightTwips !== undefined
						? { indentRightTwips: signedTwips(indentRightTwips) }
						: {}),
				},
			],
			padding,
		});
		const source = (indent?: number): LayoutTable => ({
			kind: 'table',
			id: 't',
			autofit: { columns: 2, widthPx: 4000 / 15 },
			rows: [{ cells: [cell('Transitory', indent), cell('Be', indent)] }],
		});
		// Word 16: the same grid with and without `w:ind w:right="-568"` in every cell.
		const widths = (table: LayoutTable) =>
			resolveTableAutofit(table, 600, courier).rows[0]!.cells.map((cell) => cell.widthPx);
		expect(widths(source(-568))).toEqual(widths(source()));
	});

	it.each([
		[false, 596],
		[true, 600],
	])(
		'keeps the outer half borders inside a percentage width (legacy margins %s)',
		(legacyMargins, widthPx) => {
			// Word 16: a centred 5141 pct AutoFit table with 3 pt outer borders starts its first cell
			// text 1.56 pt right of the same table without borders in mode 15, where the grid takes
			// the percentage less the outer half borders; in mode 14 the borders change nothing.
			const edge = { widthPx: 4, style: 'solid' as const, color: '#000000' };
			const source = table(['Left', 'Right']);
			source.autofit = {
				columns: 2,
				widthFraction: 1,
				...(legacyMargins ? { legacyMargins } : {}),
			};
			source.rows[0]!.cells[0]!.borders = { left: edge };
			source.rows[0]!.cells[1]!.borders = { right: edge };
			expect(resolveTableAutofit(source, 600, courier).widthPx).toBeCloseTo(widthPx, 5);
		},
	);

	it.each([
		// [left, hanging, first line, text, minimum offset, maximum offset] in twips.
		[144, 144, 0, 'HEURES', 0, 0],
		[288, 144, 0, 'HEURES', 144, 144],
		[0, 0, 144, 'HEURES', 144, 144],
		[144, 144, 0, 'ab HEURES', 144, 0],
		[720, 720, 0, 'ab HEURES', 720, 0],
		[0, 0, 720, 'HEURES ab', 720, 720],
	])(
		'sizes a column for left %d, hanging %d, first line %d and %j from the first-line indent',
		(left, hanging, firstLine, text, minOffset, maxOffset) => {
			// Word 16: the first unbreakable piece and the first line start at the first-line (or
			// hanging) indent, every other piece and line at the left indent.
			const word = (chars: number) => chars * 11 * (4 / 3) * (1229 / 2048);
			const source = (widthPx?: number): LayoutTable => ({
				kind: 'table',
				id: 't',
				autofit: { columns: 1, ...(widthPx !== undefined ? { widthPx } : {}) },
				rows: [
					{
						cells: [
							{
								paragraphs: [
									{
										...paragraph('p', text),
										indentLeftTwips: signedTwips(left),
										...(hanging ? { hangingTwips: twips(hanging) } : {}),
										...(firstLine ? { firstLineTwips: twips(firstLine) } : {}),
									},
								],
								padding,
							},
						],
					},
				],
			});
			const width = (table: LayoutTable) =>
				resolveTableAutofit(table, 600, courier).rows[0]!.cells[0]!.widthPx!;
			// A table one twip wide holds each column at its minimum; an automatic one at its maximum.
			expect(width(source(1 / 15))).toBeCloseTo(word(6) + minOffset / 15, 0);
			const longest = Math.max(word(text.length) + maxOffset / 15, word(6) + minOffset / 15);
			expect(width(source())).toBeCloseTo(longest, 0);
		},
	);

	it('sizes text after a leading hard line break from the continuation-line indent', () => {
		const plain = paragraphRange(paragraph('p', 'HEURES'), courier);
		const hanging = paragraphRange(
			{
				...paragraph('p', '\nHEURES'),
				indentLeftTwips: signedTwips(144),
				hangingTwips: twips(144),
			},
			courier,
		);
		expect(hanging.minPx).toBeCloseTo(plain.minPx + 144 / 15);
		expect(hanging.maxPx).toBeCloseTo(plain.maxPx + 144 / 15);
	});

	it('keeps a right-aligned hanging word on one line next to a fallback cell border', () => {
		const title = {
			...paragraph('title', 'HEURES'),
			align: 'right' as const,
			indentLeftTwips: signedTwips(144),
			hangingTwips: twips(144),
		};
		const source: LayoutTable = {
			kind: 'table',
			id: 't',
			autofit: { columns: 1, widthPx: 1 / 15 },
			rows: [
				{
					cells: [
						{
							paragraphs: [title],
							padding: { ...padding, left: 7.2, right: 7.2 },
							borders: { left: { widthPx: 2 / 3, style: 'solid', color: '#000000' } },
						},
					],
				},
			],
		};
		const resolved = resolveTableAutofit(source, 600, courier);
		expect(resolved.widthPx).toBeCloseTo(paragraphRange(title, courier).minPx + 14.72, 1);
		const row = layoutRow(resolved.rows[0]!, resolved.widthPx!, courier, () => {});
		expect(row.cells[0]![0]!.lines).toHaveLength(1);
	});

	it('leaves fixed-layout tables untouched', () => {
		const fixed = table(['a', 'bb'], false);
		expect(resolveTableAutofit(fixed, 600, courier)).toBe(fixed);
	});

	it('keeps preferred widths that fit between the outer cell margins in legacy AutoFit', () => {
		const source = table(['Left', 'Right']);
		source.autofit!.legacyMargins = true;
		for (const cell of source.rows[0]!.cells) {
			cell.preferredWidthPx = 100;
			cell.padding = { top: 0, right: 10, bottom: 0, left: 10 };
		}
		const resolved = resolveTableAutofit(source, 180, courier);
		expect(resolved.rows[0]!.cells.map((cell) => cell.widthPx)).toEqual([100, 100]);
	});

	it.each([
		[0, 190],
		[-10, 200],
	])(
		'ends legacy AutoFit content at the right cell margin for a table indent of %d px',
		(indentPx, widthPx) => {
			// Word 16, mode 14: a paragraph wider than the text column runs into the right cell
			// margin, and into the left one too when the table moves left to align its text.
			const source = { ...table(['Left', 'Right '.repeat(40)]), indentPx };
			source.autofit!.legacyMargins = true;
			for (const cell of source.rows[0]!.cells)
				cell.padding = { top: 0, right: 10, bottom: 0, left: 10 };
			expect(resolveTableAutofit(source, 180, courier).widthPx).toBeCloseTo(widthPx, 5);
		},
	);

	it('stops widening a cell maximum at 22 inches', () => {
		// Word 16, modes 14 and 15: past 31680 twips with its cell margins, a longer paragraph
		// leaves the columns where they are; the other column keeps its share.
		const widths = (repeat: number) =>
			resolveTableAutofit(
				table(['Alpha Beta Gamma Delta', 'lorem ipsum '.repeat(repeat)]),
				600,
				courier,
			).rows[0]!.cells.map((cell) => cell.widthPx);
		expect(widths(30)).toEqual(widths(40));
		expect(widths(16)).not.toEqual(widths(30));
	});

	it.each([
		[undefined, 200],
		[120, 190],
	])(
		'gives a centred legacy table with preferred width %s the left cell margin only without one',
		(preferredWidthPx, widthPx) => {
			// Word 16, mode 14: a centred table with a table style whose cells are all auto
			// outgrows the text column by both outer cell margins.
			const source = { ...table(['Left', 'Right '.repeat(40)]), alignment: 'center' as const };
			source.autofit!.legacyMargins = true;
			source.autofit!.leftMarginRoom = true;
			for (const cell of source.rows[0]!.cells) {
				cell.padding = { top: 0, right: 10, bottom: 0, left: 10 };
				if (preferredWidthPx) cell.preferredWidthPx = preferredWidthPx;
			}
			expect(resolveTableAutofit(source, 180, courier).widthPx).toBeCloseTo(widthPx, 5);
		},
	);

	it('sizes columns to their content and keeps one object per text column width', () => {
		const source = table(['A', 'Hello world']);
		const resolved = resolveTableAutofit(source, 600, courier);
		const char = ((11 * 96) / 72) * (1229 / 2048);
		const cells = resolved.rows[0]!.cells;
		expect(Math.abs(cells[0]!.widthPx! - char)).toBeLessThan(0.07);
		expect(Math.abs(cells[1]!.widthPx! - 11 * char)).toBeLessThan(0.07);
		expect(cells[1]!.xPx).toBe(cells[0]!.widthPx);
		expect(resolveTableAutofit(source, 600, courier)).toBe(resolved);
		expect(resolveTableAutofit(source, 500, courier)).not.toBe(resolved);
		// Paragraph objects are shared, so footnote and keep lookups by paragraph still match.
		expect(cells[0]!.paragraphs[0]).toBe(source.rows[0]!.cells[0]!.paragraphs[0]);
	});

	it('sizes a cell holding a nested AutoFit table from the nested columns', () => {
		const inner = table(['Hello', 'world']);
		const outer: LayoutTable = {
			...table(['', 'x']),
			rows: [
				{
					cells: [
						{ paragraphs: [], blocks: [inner], padding },
						{ paragraphs: [paragraph('x', 'x')], padding },
					],
				},
			],
		};
		const char = ((11 * 96) / 72) * (1229 / 2048);
		const resolved = resolveTableAutofit(outer, 600, courier);
		expect(Math.abs(resolved.rows[0]!.cells[0]!.widthPx! - 10 * char)).toBeLessThan(0.14);
	});

	it('uses explicit spans to size columns that are only present in merged cells', () => {
		const cell = (id: string, widthTwips: number, gridSpan = 1) => ({
			paragraphs: [paragraph(id, 'text')],
			padding,
			preferredWidthPx: widthTwips / 15,
			gridSpan,
		});
		const source: LayoutTable = {
			kind: 'table',
			id: 't',
			autofit: { columns: 4, widthPx: 9644 / 15 },
			rows: [
				{ cells: [cell('a', 4106, 2), cell('b', 4966)] },
				{ cells: [cell('c', 2127), cell('d', 7512, 3)] },
			],
		};
		const resolved = resolveTableAutofit(source, 600, courier);
		expect(resolved.widthPx).toBeCloseTo(9644 / 15, 5);
		expect(resolved.rows[0]!.cells[0]!.widthPx).toBeCloseTo(4108 / 15, 5);
		expect(resolved.rows[1]!.cells[0]!.widthPx).toBeCloseTo(2128 / 15, 5);
		expect(resolved.rows[1]!.cells[1]!.widthPx).toBeCloseTo(7516 / 15, 5);
	});

	it('keeps the columns and says so when a merged cell prefers another width than they do', () => {
		const cell = (id: string, widthTwips: number, gridSpan = 1) => ({
			paragraphs: [paragraph(id, 'A')],
			padding,
			preferredWidthPx: widthTwips / 15,
			gridSpan,
		});
		const notes: string[] = [];
		const widths = (merged: number) =>
			resolveTableAutofit(
				{
					kind: 'table',
					id: 't',
					autofit: { columns: 3 },
					rows: [
						{ cells: [cell('a', 1000), cell('b', 1000), cell('c', 1000)] },
						{ cells: [cell('d', merged, 2), cell('e', 1000)] },
					],
				},
				600,
				courier,
				(message) => notes.push(message),
			).rows[0]!.cells.map((resolved) => Math.round(resolved.widthPx! * 15));
		// How Word divides the difference has not been measured (AUTOFIT_SPAN_PREFERRED_NOTE).
		expect(widths(1500)).toEqual([1000, 1000, 1000]);
		expect(notes).toContain(AUTOFIT_SPAN_PREFERRED_NOTE);
	});

	it('keeps a column that only merged cells cover when every row reaches the last column', () => {
		const cell = (id: string, widthTwips: number, gridSpan = 1) => ({
			paragraphs: [paragraph(id, 'text')],
			padding,
			preferredWidthPx: widthTwips / 15,
			gridSpan,
		});
		// Column 3 (180 twips) is only ever the end of a two-column span or the start of another.
		const source: LayoutTable = {
			kind: 'table',
			id: 't',
			autofit: { columns: 4, widthPx: 9884 / 15 },
			rows: [
				{ cells: [cell('a', 6104), cell('b', 2160, 2), cell('c', 1620)] },
				{ cells: [cell('d', 9884, 4)] },
				{ cells: [cell('e', 6104), cell('f', 1980), cell('g', 1800, 2)] },
			],
		};
		const resolved = resolveTableAutofit(source, 700, courier);
		expect(resolved.widthPx).toBeCloseTo(9884 / 15, 5);
		expect(resolved.rows[0]!.cells[2]!.widthPx).toBeCloseTo(1620 / 15, 5);
		expect(resolved.rows[2]!.cells[2]!.widthPx).toBeCloseTo(1800 / 15, 5);
	});

	it('keeps the preferred grid under a no-wrap span even when one column is always merged', () => {
		const cell = (id: string, width: number, gridSpan = 1, noWrap = false) => ({
			paragraphs: [paragraph(id, id)],
			padding,
			preferredWidthPx: width / 15,
			gridSpan,
			...(noWrap ? { noWrap: true as const } : {}),
		});
		const source: LayoutTable = {
			kind: 'table',
			id: 'preferred-span',
			autofit: { columns: 5, widthPx: 6000 / 15 },
			rows: [
				{ cells: [cell('a', 1000), cell('b', 1000), cell('title', 4000, 3, true)] },
				{ cells: [cell('c', 1000), cell('d', 1000), cell('e', 1200), cell('f', 2800, 2)] },
				{ cells: [cell('g', 1000), cell('h', 1000), cell('i', 2000, 2), cell('j', 2000)] },
			],
		};
		const resolved = resolveTableAutofit(source, 624, courier);
		expect(
			resolved.rows.map((row) => row.cells.map((cell) => Math.round(cell.widthPx! * 15))),
		).toEqual([
			[1000, 1000, 4000],
			[1000, 1000, 1200, 2800],
			[1000, 1000, 2000, 2000],
		]);
	});

	it('spreads a merged cell over columns whose preferred widths hold it in their proportion', () => {
		const cell = (id: string, text: string, width: number, gridSpan = 1) => ({
			paragraphs: [paragraph(id, text)],
			padding,
			preferredWidthPx: width / 15,
			gridSpan,
		});
		// Column 3 (3572 twips) only exists inside merged cells; column 4 (54) holds one empty cell.
		const source: LayoutTable = {
			kind: 'table',
			id: 'narrow-last-column',
			autofit: { columns: 4, widthPx: 10003 / 15 },
			rows: [
				{ cells: [cell('a', 'Heading', 4253), cell('b', 'Heading', 5750, 3)] },
				{ cells: [cell('c', '', 4253), cell('d', '', 5696, 2), cell('e', '', 54)] },
				{
					cells: [
						cell('f', 'Text', 4253),
						cell('g', 'Title', 2124),
						cell('h', 'Description of the expected results', 3626, 2),
					],
				},
			],
		};
		const resolved = resolveTableAutofit(source, 700, courier);
		expect(
			resolved.rows.map((row) => row.cells.map((cell) => Math.round(cell.widthPx! * 15))),
		).toEqual([
			[4253, 5750],
			[4253, 5696, 54],
			[4253, 2124, 3626],
		]);
	});

	// Word 16 (`table-word-layout` q01-q19, z591-z594): an automatic-width table breaks words that
	// do not fit the text column, sharing the room beyond the cell margins in proportion to the
	// longest words; only a table whose own width reaches the text column widens to them (#591).
	it('breaks unbreakable words inside the text column, in proportion to them (#591)', () => {
		const char = ((11 * 96) / 72) * (1229 / 2048);
		const longWord = 'https://example.com/a/very/long/unbroken/address';
		const resolved = resolveTableAutofit(table([longWord, 'xy']), 20 * char, courier);
		const cells = resolved.rows[0]!.cells;
		expect(resolved.widthPx!).toBeCloseTo(20 * char, 1);
		const content = (cell: (typeof cells)[number]) => cell.widthPx! - 2 * padding.left;
		expect(content(cells[0]!) / content(cells[1]!)).toBeCloseTo(longWord.length / 2, 0);
	});

	it('keeps many narrow columns inside the text column rather than widening it (#591)', () => {
		const words = Array.from({ length: 12 }, (_, index) => `Colonne${index + 1}`);
		const resolved = resolveTableAutofit(table(words), 600, courier);
		expect(resolved.widthPx!).toBeCloseTo(600, 1);
	});

	it('widens to the longest words a table whose own width reaches the text column (#591)', () => {
		const words = Array.from({ length: 12 }, (_, index) => `Colonne${index + 1}`);
		const char = ((11 * 96) / 72) * (1229 / 2048);
		const source = { ...table(words), autofit: { columns: 12, widthPx: 600 } };
		const resolved = resolveTableAutofit(source, 600, courier);
		expect(resolved.widthPx!).toBeGreaterThan(600);
		expect(resolved.rows[0]!.cells[0]!.widthPx!).toBeGreaterThanOrEqual(words[0]!.length * char);
	});

	it('lets a preferred table width below the minimum give way to the minimum', () => {
		const source = {
			...table(['Supercalifragilistic', 'xy']),
			autofit: { columns: 2, widthPx: 20 },
		};
		const char = ((11 * 96) / 72) * (1229 / 2048);
		const resolved = resolveTableAutofit(source, 600, courier);
		expect(resolved.rows[0]!.cells[0]!.widthPx!).toBeGreaterThanOrEqual(20 * char - 0.07);
	});
});
