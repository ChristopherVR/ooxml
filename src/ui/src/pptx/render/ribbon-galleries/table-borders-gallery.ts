/**
 * Table Design > Borders: No Border, All Borders, Outside Borders, Inside Borders, the four
 * single edges, Inside Horizontal, Inside Vertical and the two diagonals, applied to the
 * selected cell range, or to the whole table when the table frame is selected.
 *
 * An outside edge is also written on the neighbouring cell's matching edge, so the two cells
 * that share a grid line agree. The line is a solid 1 pt black rule: PowerPoint draws with the
 * Draw Borders pen (style, weight and colour), which this viewer does not have yet, and its
 * default pen is used. Choosing an edge always adds it; PowerPoint also removes an edge that is
 * already there.
 *
 * @module render/ribbon-galleries/table-borders-gallery
 */
import type { PptxTableCellStyle } from 'ooxml-core/pptx';

import type { RibbonGalleryModule } from './gallery-module';
import type { RibbonGalleryContext } from './gallery-types';
import { mapCellStyles, selectionBounds, type TableSelectionBounds } from './table-layout-ops';

/** 1 pt in CSS px (12700 EMU). */
const PEN_WIDTH = 96 / 72;
const PEN_COLOR = '#000000';

type Side = 'Top' | 'Bottom' | 'Left' | 'Right';
type EdgeClass =
	| 'outsideTop'
	| 'outsideBottom'
	| 'outsideLeft'
	| 'outsideRight'
	| 'insideH'
	| 'insideV';

export type TableBorderId =
	| 'noBorder'
	| 'allBorders'
	| 'outsideBorders'
	| 'insideBorders'
	| 'topBorder'
	| 'bottomBorder'
	| 'leftBorder'
	| 'rightBorder'
	| 'insideHorizontalBorder'
	| 'insideVerticalBorder'
	| 'diagonalDownBorder'
	| 'diagonalUpBorder';

interface Entry {
	id: TableBorderId;
	label: string;
	edges: readonly EdgeClass[];
	diagonal?: 'Down' | 'Up';
	/** Tile path in a 20 x 20 box, drawn over a dotted 2 x 2 grid. */
	path: string;
}

const OUTSIDE: readonly EdgeClass[] = [
	'outsideTop',
	'outsideBottom',
	'outsideLeft',
	'outsideRight',
];
const INSIDE: readonly EdgeClass[] = ['insideH', 'insideV'];

const ENTRIES: readonly Entry[] = [
	{ id: 'bottomBorder', label: 'Bottom Border', edges: ['outsideBottom'], path: 'M2 18h16' },
	{ id: 'topBorder', label: 'Top Border', edges: ['outsideTop'], path: 'M2 2h16' },
	{ id: 'leftBorder', label: 'Left Border', edges: ['outsideLeft'], path: 'M2 2v16' },
	{ id: 'rightBorder', label: 'Right Border', edges: ['outsideRight'], path: 'M18 2v16' },
	{ id: 'noBorder', label: 'No Border', edges: [...OUTSIDE, ...INSIDE], path: '' },
	{
		id: 'allBorders',
		label: 'All Borders',
		edges: [...OUTSIDE, ...INSIDE],
		path: 'M2 2h16v16H2zM2 10h16M10 2v16',
	},
	{ id: 'outsideBorders', label: 'Outside Borders', edges: OUTSIDE, path: 'M2 2h16v16H2z' },
	{ id: 'insideBorders', label: 'Inside Borders', edges: INSIDE, path: 'M2 10h16M10 2v16' },
	{
		id: 'insideHorizontalBorder',
		label: 'Inside Horizontal Border',
		edges: ['insideH'],
		path: 'M2 10h16',
	},
	{
		id: 'insideVerticalBorder',
		label: 'Inside Vertical Border',
		edges: ['insideV'],
		path: 'M10 2v16',
	},
	{
		id: 'diagonalDownBorder',
		label: 'Diagonal Down Border',
		edges: [],
		diagonal: 'Down',
		path: 'M2 2l16 16',
	},
	{
		id: 'diagonalUpBorder',
		label: 'Diagonal Up Border',
		edges: [],
		diagonal: 'Up',
		path: 'M2 18L18 2',
	},
];

/** A fixed tile from the catalogue path; never built from document text. */
function tile(entry: Entry): string {
	const grid =
		'<path d="M2 2h16v16H2zM2 10h16M10 2v16" fill="none" stroke="currentColor" stroke-opacity="0.35" stroke-dasharray="1 1.5"/>';
	const line = entry.path
		? `<path d="${entry.path}" fill="none" stroke="currentColor" stroke-width="1.6"/>`
		: '';
	return `<svg xmlns="http://www.w3.org/2000/svg" width="28" height="28" viewBox="0 0 20 20" role="img" aria-hidden="true">${grid}${line}</svg>`;
}

interface Line {
	width: number;
	color: string;
}

const PEN: Line = { width: PEN_WIDTH, color: PEN_COLOR };
const NONE: Line = { width: 0, color: 'transparent' };

const EDGE_KEYS = {
	Top: { width: 'borderTopWidth', color: 'borderTopColor', dash: 'borderTopDash' },
	Bottom: { width: 'borderBottomWidth', color: 'borderBottomColor', dash: 'borderBottomDash' },
	Left: { width: 'borderLeftWidth', color: 'borderLeftColor', dash: 'borderLeftDash' },
	Right: { width: 'borderRightWidth', color: 'borderRightColor', dash: 'borderRightDash' },
} as const satisfies Record<Side, Record<'width' | 'color' | 'dash', keyof PptxTableCellStyle>>;

const DIAGONAL_KEYS = {
	Down: { width: 'borderDiagDownWidth', color: 'borderDiagDownColor' },
	Up: { width: 'borderDiagUpWidth', color: 'borderDiagUpColor' },
} as const satisfies Record<'Down' | 'Up', Record<'width' | 'color', keyof PptxTableCellStyle>>;

function withEdge(style: PptxTableCellStyle, side: Side, line: Line): PptxTableCellStyle {
	const keys = EDGE_KEYS[side];
	const next: PptxTableCellStyle = { ...style };
	next[keys.width] = line.width;
	next[keys.color] = line.color;
	next[keys.dash] = 'solid';
	return next;
}

/** Which edges of cell (row, column) the entry draws, and with what line. */
function edgesFor(
	entry: Entry,
	range: TableSelectionBounds,
	row: number,
	column: number,
): Array<[Side, Line]> {
	const line = entry.id === 'noBorder' ? NONE : PEN;
	const has = (edge: EdgeClass) => entry.edges.includes(edge);
	const inRows = row >= range.minRow && row <= range.maxRow;
	const inColumns = column >= range.minColumn && column <= range.maxColumn;
	const out: Array<[Side, Line]> = [];
	if (inRows && inColumns) {
		const top = row === range.minRow ? has('outsideTop') : has('insideH');
		const bottom = row === range.maxRow ? has('outsideBottom') : has('insideH');
		const left = column === range.minColumn ? has('outsideLeft') : has('insideV');
		const right = column === range.maxColumn ? has('outsideRight') : has('insideV');
		if (top) out.push(['Top', line]);
		if (bottom) out.push(['Bottom', line]);
		if (left) out.push(['Left', line]);
		if (right) out.push(['Right', line]);
		return out;
	}
	// The neighbour across an outside edge takes the same line on the edge it shares.
	if (inColumns && row === range.minRow - 1 && has('outsideTop')) out.push(['Bottom', line]);
	if (inColumns && row === range.maxRow + 1 && has('outsideBottom')) out.push(['Top', line]);
	if (inRows && column === range.minColumn - 1 && has('outsideLeft')) out.push(['Right', line]);
	if (inRows && column === range.maxColumn + 1 && has('outsideRight')) out.push(['Left', line]);
	return out;
}

function restyleFor(entry: Entry, range: TableSelectionBounds) {
	return (row: number, column: number, style: PptxTableCellStyle | undefined) => {
		let next: PptxTableCellStyle | undefined;
		for (const [side, line] of edgesFor(entry, range, row, column)) {
			next = withEdge(next ?? { ...style }, side, line);
		}
		const inRange =
			row >= range.minRow &&
			row <= range.maxRow &&
			column >= range.minColumn &&
			column <= range.maxColumn;
		if (inRange && entry.diagonal) {
			const keys = DIAGONAL_KEYS[entry.diagonal];
			next = { ...(next ?? style) };
			next[keys.width] = PEN_WIDTH;
			next[keys.color] = PEN_COLOR;
		}
		if (inRange && entry.id === 'noBorder') {
			next = { ...(next ?? style) };
			delete next.borderDiagDownWidth;
			delete next.borderDiagDownColor;
			delete next.borderDiagUpWidth;
			delete next.borderDiagUpColor;
		}
		return next;
	};
}

function tableRange(ctx: RibbonGalleryContext): TableSelectionBounds | null {
	const data = ctx.element?.type === 'table' ? ctx.element.tableData : undefined;
	if (!data || data.rows.length === 0) {
		return null;
	}
	const selected = selectionBounds(ctx.selectedTableCells ?? []);
	if (selected) {
		return selected;
	}
	const columns = Math.max(...data.rows.map((row) => row.cells.length));
	return { minRow: 0, maxRow: data.rows.length - 1, minColumn: 0, maxColumn: columns - 1 };
}

export const TABLE_BORDERS_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		return {
			id: 'tableBorders',
			labelKey: 'pptx.gallery.tableDesign.borders',
			label: 'Borders',
			disabled: ctx.element?.type !== 'table',
			sections: [
				{
					id: 'borders',
					columns: 4,
					tileWidth: 28,
					tileHeight: 28,
					items: ENTRIES.map((entry) => ({
						id: entry.id,
						labelKey: `pptx.gallery.tableDesign.border.${entry.id}`,
						label: entry.label,
						previewSvg: tile(entry),
						applied: false,
					})),
				},
			],
		};
	},
	apply(itemId, ctx) {
		const element = ctx.element;
		const entry = ENTRIES.find((candidate) => candidate.id === itemId);
		const range = tableRange(ctx);
		if (element?.type !== 'table' || !entry || !range) {
			return null;
		}
		return mapCellStyles(element, restyleFor(entry, range));
	},
};
