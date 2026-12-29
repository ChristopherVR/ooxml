import { expect, it } from 'vitest';
import type { PptxTableCell } from '../core/types/table';
import type { PptxElement } from '../core/types/elements';
import { SvgExporter, type SvgExportOptions } from './SvgExporter';
import { svgTableCells } from './svg-table-cell';
import { withStaticTableStyles } from './static-table-style';

type CellStyle = NonNullable<PptxTableCell['style']>;

const line = { width: 12700, color: '#FFFFFF' };
const styleMap = {
	'{STYLE}': {
		styleId: '{STYLE}',
		styleName: 'Lines',
		wholeTblBorders: { insideH: line, insideV: line, left: line, right: line },
		firstRowBorders: { bottom: { width: 38100, color: '#00FF00' } },
	},
};

/** The lines of a 2 x 2 table of 100 px squares, as `x1,y1,x2,y2 colour width`. */
function lines(
	cells: CellStyle[][],
	table: object = {},
	texts?: string[][],
	options: SvgExportOptions = {},
	tableStyleMap: object = styleMap,
) {
	const element = {
		id: 'table',
		type: 'table',
		x: 0,
		y: 0,
		width: 200,
		height: 200,
		tableData: {
			tableStyleId: '{STYLE}',
			columnWidths: [0.5, 0.5],
			rows: cells.map((row, ri) => ({
				height: 100,
				cells: row.map((style, ci) => ({ text: texts?.[ri]?.[ci] ?? '', style })),
			})),
			...table,
		},
	} as unknown as PptxElement;
	const slide = withStaticTableStyles(
		{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [element] },
		{ tableStyleMap } as never,
		() => {},
	);
	const svg = SvgExporter.exportSlide(slide, 200, 200, { physicalTextSize: true, ...options });
	return {
		svg,
		lines: [
			...svg.matchAll(
				/<line x1="([^"]+)" y1="([^"]+)" x2="([^"]+)" y2="([^"]+)" stroke="([^"]+)" stroke-width="([^"]+)"/gu,
			),
		].map(([, x1, y1, x2, y2, color, width]) => `${x1},${y1},${x2},${y2} ${color} ${width}`),
	};
}

const red = { borderBottomColor: '#FF0000', borderBottomWidth: 4 };

it("draws a cell's own bottom line over the style line of the cell below", () => {
	const drawn = lines([
		[red, {}],
		[{}, {}],
	]).lines;
	expect(drawn.filter((entry) => entry.startsWith('0,100,100,100'))).toEqual([
		'0,100,100,100 #FF0000 4',
	]);
	expect(drawn.filter((entry) => entry.startsWith('100,100,200,100'))).toHaveLength(1);
});

it("draws a cell's own right line over the style line of the cell to the right", () => {
	const own = { borderRightColor: '#FF0000', borderRightWidth: 4 };
	const drawn = lines([
		[own, {}],
		[{}, {}],
	]).lines;
	expect(drawn.filter((entry) => entry.startsWith('100,0,100,100'))).toEqual([
		'100,0,100,100 #FF0000 4',
	]);
});

it('settles two lines of one kind by the style part, then by the width', () => {
	const header = lines(
		[
			[{}, {}],
			[{}, {}],
		],
		{ firstRowHeader: true },
	).lines;
	// The header row's own rule wins over the inner lines of the whole table.
	expect(
		header.filter((entry) => entry.includes(',100,') && entry.includes('#00FF00')),
	).toHaveLength(2);
	expect(header.some((entry) => /^\d+,100,\d+,100 #FFFFFF/u.test(entry))).toBe(false);

	const thin = { borderTopColor: '#0000FF', borderTopWidth: 1 };
	expect(
		lines([
			[red, {}],
			[thin, {}],
		]).lines,
	).toContain('0,100,100,100 #FF0000 4');
	const thick = { borderTopColor: '#0000FF', borderTopWidth: 6 };
	expect(
		lines([
			[red, {}],
			[thick, {}],
		]).lines,
	).toContain('0,100,100,100 #0000FF 6');
});

it('draws no diagonal line whose fill the file switched off', () => {
	// The reader keeps the width of `<a:lnTlToBr w="12700"><a:noFill/>` and no colour.
	const drawn = lines([[{ borderDiagDownWidth: 1.33, borderDiagUpWidth: 1.33 }]], {
		columnWidths: [1],
	});
	expect(drawn.lines.filter((entry) => entry.startsWith('0,0,200,100'))).toEqual([]);
	expect(drawn.svg).not.toContain('#CCCCCC');
});

it('makes room for text that needs more height than its row has', () => {
	const words = 'many words that need several lines in a narrow cell '.repeat(3);
	const { svg } = lines(
		[
			[{}, {}],
			[{}, {}],
		],
		{},
		[
			[words, 'A'],
			['Below', 'B'],
		],
	);
	const top = /translate\(0 ([\d.]+)\)"><text[^>]*>(?:<tspan[^>]*>)?Below/u.exec(svg)?.[1];
	expect(Number(top)).toBeGreaterThan(130);
});

const cell = (more: Partial<PptxTableCell> = {}) => ({ text: '', ...more }) as PptxTableCell;
const spans = (cells: PptxTableCell[][], columns: number) =>
	svgTableCells(
		cells.map((row) => ({ cells: row })),
		columns,
	).map(({ span }) => [span.row, span.column, span.rows, span.columns]);

it('gives a merged cell its whole block and ends a span at the first cell that shows', () => {
	const merged = [
		[cell({ gridSpan: 2, rowSpan: 2 }), cell({ hMerge: true }), cell()],
		[cell({ vMerge: true }), cell({ hMerge: true, vMerge: true }), cell()],
	];
	expect(spans(merged, 3)).toEqual([
		[0, 0, 2, 2],
		[0, 2, 1, 1],
		[1, 2, 1, 1],
	]);
	const overlapping = [
		[cell({ rowSpan: 99_999, gridSpan: 99_999 }), cell()],
		[cell({ vMerge: true }), cell()],
		[cell(), cell()],
	];
	expect(spans(overlapping, 2)).toEqual([
		[0, 0, 2, 1],
		[0, 1, 1, 1],
		[1, 1, 1, 1],
		[2, 0, 1, 1],
		[2, 1, 1, 1],
	]);
});

it('gives no grid unit to two spans that reach it from above and from the left', () => {
	const cells = [
		[cell(), cell({ rowSpan: 2 })],
		[cell({ gridSpan: 2 }), cell({ vMerge: true })],
	];
	expect(spans(cells, 2)).toEqual([
		[0, 0, 1, 1],
		[0, 1, 2, 1],
		[1, 0, 1, 1],
	]);
});

it('draws a right-to-left table from the right and keeps the sides of a cell', () => {
	const left = { borderLeftColor: '#FF0000', borderLeftWidth: 4 };
	const { svg, lines: drawn } = lines(
		[
			[left, {}],
			[{}, {}],
		],
		{ rtl: true, columnWidths: [0.25, 0.75] },
		[
			['A', 'B'],
			['', ''],
		],
	);
	// The first column is the 50 px at the right; its own left line is the inner edge.
	expect(svg).toMatch(/translate\(150 0\)"><text[^>]*>(?:<tspan[^>]*>)?A/u);
	expect(svg).toMatch(/translate\(0 0\)"><text[^>]*>(?:<tspan[^>]*>)?B/u);
	expect(drawn).toContain('150,0,150,100 #FF0000 4');
});

it('styles the first column of a right-to-left table at the right', () => {
	const element = {
		id: 'table',
		type: 'table',
		x: 0,
		y: 0,
		width: 200,
		height: 100,
		tableData: {
			rtl: true,
			columnWidths: [0.5, 0.5],
			rows: [{ height: 100, cells: [cell({ style: { backgroundColor: '#112233' } }), cell()] }],
		},
	} as unknown as PptxElement;
	const svg = SvgExporter.exportSlide(
		{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [element] },
		200,
		100,
		{ physicalTextSize: true },
	);
	expect(svg).toMatch(/<rect x="100" y="0" width="100" height="100" fill="#112233"/u);
});

it('grows a row by one line only when the widths of its text are known', () => {
	// Two lines of 24 px text need 57.6 px and the insets 9.6: one line more than the row has.
	const below = (measured: boolean) => {
		const { svg } = lines(
			[
				[{}, {}],
				[{}, {}],
			],
			{
				rows: [
					{ height: 40, cells: [cell({ text: 'aaa bbb' }), cell()] },
					{ height: 40, cells: [cell({ text: 'Below' }), cell()] },
				],
			},
			undefined,
			{
				measureText: (text, { size }) => (text.length * size) / 2,
				knowsTextWidth: () => measured,
			},
		);
		return Number(/translate\(0 ([\d.]+)\)"><text[^>]*>(?:<tspan[^>]*>)?Below/u.exec(svg)?.[1]);
	};
	expect(below(false)).toBe(40);
	expect(below(true)).toBeGreaterThan(60);
});

it('mirrors the outline of a table style in a right-to-left table', () => {
	const outline = {
		'{STYLE}': {
			styleId: '{STYLE}',
			styleName: 'Outline',
			wholeTblBorders: {
				left: { width: 2, color: '#111111' },
				right: { width: 2, color: '#222222' },
			},
			firstColBorders: { right: { width: 4, color: '#00FF00' } },
		},
	};
	const drawn = lines(
		[[{}, {}]],
		{ rtl: true, firstCol: true },
		undefined,
		{},
		outline,
	).lines.sort();
	// The first column is at the right: its outline is the right edge, its separator the middle.
	expect(drawn).toEqual([
		expect.stringMatching(/^0,0,0,100 #222222/u),
		expect.stringMatching(/^100,0,100,100 #00FF00/u),
		expect.stringMatching(/^200,0,200,100 #111111/u),
	]);
});
it('draws the table background picture once over the whole table', () => {
	const PNG =
		'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
	const element = {
		id: 'table',
		type: 'table',
		x: 0,
		y: 0,
		width: 200,
		height: 200,
		tableData: {
			columnWidths: [0.5, 0.5],
			tableFill: { schemeColor: '', image: { data: PNG } },
			rows: [0, 1].map(() => ({ height: 100, cells: [{ text: '' }, { text: '' }] })),
		},
	} as unknown as PptxElement;
	const svg = SvgExporter.exportSlide(
		{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [element] },
		200,
		200,
		{ physicalTextSize: true },
	);
	expect(svg.match(/<image\b/gu)).toHaveLength(1);
	expect(svg).toMatch(/<image\b[^>]*width="200"[^>]*height="200"/u);
});

it('tiles a repeating cell picture', () => {
	const PNG =
		'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
	const element = {
		id: 'table',
		type: 'table',
		x: 0,
		y: 0,
		width: 200,
		height: 100,
		tableData: {
			columnWidths: [1],
			rows: [
				{
					height: 100,
					cells: [
						{
							text: '',
							style: {
								fillMode: 'image',
								backgroundImageFillData: PNG,
								backgroundImageFillTile: { tileScaleX: 1, tileScaleY: 1 },
							},
						},
					],
				},
			],
		},
	} as unknown as PptxElement;
	const svg = SvgExporter.exportSlide(
		{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [element] },
		200,
		100,
		{ physicalTextSize: true, tileSize: () => ({ width: 96, height: 96 }) },
	);
	expect(svg).toContain('<pattern');
});
