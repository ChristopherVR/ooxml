import { expect, it } from 'vitest';
import type { PptxTableCell } from '../core/types/table';
import type { PptxElement } from '../core/types/elements';
import { SvgExporter } from './SvgExporter';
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
function lines(cells: CellStyle[][], table: object = {}, texts?: string[][]) {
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
		{ tableStyleMap: styleMap } as never,
		() => {},
	);
	const svg = SvgExporter.exportSlide(slide, 200, 200, { physicalTextSize: true });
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
